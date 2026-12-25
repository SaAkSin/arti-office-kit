{ What a model can do with a whiteboard }
unit Office.Ai.Boards;

interface

uses
  SysUtils, Classes, Math, Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor,
  Office.Drawio.Xml, Office.Board.Model, Office.Board.Edit, Office.Board.Session,
  Office.BoardView;

type
  TBoardSkill = class(TAiEditorSkill)
  private
    FView: TBoardView;
    procedure Edit(Input: TJson; var Answer: TAiToolAnswer);
    procedure ApplyTemplate(Input: TJson; var Answer: TAiToolAnswer);
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: TBoardView);
    function Prompt: string; override;
    function Context: string; override;
    function Pictures: TAiImages; override;
  end;

{ The board as text: its pages, and the objects of one page, or of all when there is no page.
  Nothing when there is no such page. IsSelected may be nil. }
function BoardTable(Doc: TJson; const Page: string; Session: TBoardSession = nil): string;

implementation

const
  OpLimit = 200;
  TableLimit = 60000;

function FormatOf(Page: TJson): string;
begin
  Result := Format('[%s %.0fx%.0f', [TextIn(Page, 'format', 'freeform'), NumberOf(Page, 'width'),
    NumberOf(Page, 'height')]);
end;

{ By its id, its title or its number }
function PageBy(Doc: TJson; const Name: string): TJson;
var
  I: Integer;
  Pages: TJson;
begin
  Result := FindPage(Doc, Name);
  if Result <> nil then
    Exit;
  Pages := BoardPages(Doc);
  for I := 0 to Pages.Count - 1 do
    if (Name <> '') and SameText(TextIn(Pages[I], 'title'), Name) then
      Exit(Pages[I]);
  I := StrToIntDef(Name, 0);
  if (I >= 1) and (I <= Pages.Count) then
    Result := Pages[I - 1];
end;

function EndText(AnEnd: TJson): string;
begin
  if TextIn(AnEnd, 'objectId') <> '' then
    Result := TextIn(AnEnd, 'objectId')
  else
    Result := Format('(%.0f,%.0f)', [NumberOf(AnEnd, 'x'), NumberOf(AnEnd, 'y')]);
end;

function PlainOf(Item: TJson): string;
var
  Kind: string;
  Props: TJson;
  R, C: Integer;
begin
  Kind := TextIn(Item, 'kind');
  Props := Item.Find('props');
  Result := '';
  if Kind = 'table' then
  begin
    for R := 0 to Props.Find('rowIds').Count - 1 do
    begin
      if R > 0 then
        Result := Result + ' ; ';
      for C := 0 to Props.Find('colIds').Count - 1 do
      begin
        if C > 0 then
          Result := Result + ' | ';
        Result := Result + CellText(Props, R, C);
      end;
    end;
  end
  else if Kind = 'connector' then
    Result := RichToPlain(Props.Find('label'))
  else if Kind = 'link' then
    Result := TextIn(Props, 'title')
  else if Kind = 'image' then
    Result := TextIn(Props, 'alt')
  else if Kind = 'sticker' then
    Result := TextIn(Props, 'stickerId')
  else if Kind <> 'stroke' then
    Result := RichToPlain(Props.Find('text'));
  Result := StringReplace(Trim(Result), #10, ' / ', [rfReplaceAll]);
end;

function BoardTable(Doc: TJson; const Page: string; Session: TBoardSession): string;
var
  Pages, Chosen, Item, Props: TJson;
  Items: TList;
  I, J: Integer;
  Lines, Title, Line, Kind, Text: string;
begin
  Chosen := nil;
  if Page <> '' then
  begin
    Chosen := PageBy(Doc, Page);
    if Chosen = nil then
      Exit('');
  end;
  Pages := BoardPages(Doc);
  Lines := '';
  if Trim(TextIn(Doc, 'title')) <> '' then
    Lines := 'Board: ' + Trim(TextIn(Doc, 'title')) + #10;
  Lines := Lines + Format('Pages (%d):'#10, [Pages.Count]);
  for I := 0 to Pages.Count - 1 do
  begin
    Title := Trim(TextIn(Pages[I], 'title'));
    if Title = '' then
      Title := 'Page ' + IntToStr(I + 1);
    Items := PageObjects(Doc, TextIn(Pages[I], 'id'));
    try
      Lines := Lines + Format('  - %s "%s" %s, %d objects]'#10, [TextIn(Pages[I], 'id'), Title,
        FormatOf(Pages[I]), Items.Count]);
    finally
      Items.Free;
    end;
  end;
  for I := 0 to Pages.Count - 1 do
  begin
    if (Chosen <> nil) and (Pages[I] <> Chosen) then
      Continue;
    Title := Trim(TextIn(Pages[I], 'title'));
    if Title = '' then
      Title := TextIn(Pages[I], 'id');
    Lines := Lines + Format(#10'Page %s "%s" %s]:'#10, [TextIn(Pages[I], 'id'), Title,
      FormatOf(Pages[I])]);
    Items := PageObjects(Doc, TextIn(Pages[I], 'id'));
    try
      if Items.Count = 0 then
        Lines := Lines + '  (empty)'#10
      else
        Lines := Lines + '  id | kind | rect | details'#10;
      for J := 0 to Items.Count - 1 do
      begin
        Item := TJson(Items[J]);
        Props := Item.Find('props');
        Kind := TextIn(Item, 'kind');
        Line := '';
        if Kind = 'shape' then
          Line := ' shape=' + TextIn(Props, 'shape')
        else if Kind = 'connector' then
          Line := Format(' %s -> %s', [EndText(Props.Find('start')), EndText(Props.Find('end'))]);
        Text := PlainOf(Item);
        if Text <> '' then
          Line := Line + ' "' + Text + '"';
        if Kind = 'link' then
          Line := Line + ' url=' + TextIn(Props, 'url');
        if (Session <> nil) and Session.IsSelected(TextIn(Item, 'id')) then
          Line := Line + ' [SELECTED]';
        Lines := Lines + Format('  %s | %s | %.0f,%.0f %.0fx%.0f |%s'#10, [TextIn(Item, 'id'),
          Kind, NumberOf(Item, 'x'), NumberOf(Item, 'y'), NumberOf(Item, 'width'),
          NumberOf(Item, 'height'), Line]);
        if Length(Lines) > TableLimit then
          Exit(Lines + '  (cut: read this page on its own, or look at the picture)');
      end;
    finally
      Items.Free;
    end;
  end;
  Result := TrimRight(Lines);
end;

constructor TBoardSkill.Create(View: TBoardView);
begin
  inherited Create;
  FView := View;
  AddTool('read_board', 'Read the board as a table: its pages and their objects with ids, ' +
    'places and texts.', Fields(['page text id, title or number of a page; all pages when ' +
      'left out']));
  AddTool('edit_board', 'Change the board with a list of steps, in order. All or nothing, as ' +
    'one step for the user.'#10 +
    'add {kind, text?, x?, y?, width?, height?, near?}: without a place the app finds a free ' +
    'one. Kinds: sticky {color}; text; shape {shape: rectangle, rounded_rectangle, ellipse, ' +
    'diamond, triangle, …, fill, stroke, strokeWidth, lineStyle}; connector {from, to: ids of ' +
    'objects or {x, y}, text as its label, props: {routing: straight|elbow|curved, startHead, ' +
    'endHead: none|arrow|triangle}}; table {props: {rows, cols, data: rows of texts, ' +
    'headerRow}}; link {url, title, description}. An id you give yourself can be used by ' +
    'later steps.'#10 +
    'update {id, and what is to change; tables take tablePatch: {rows, cols, cells: [{row, ' +
    'col, text}]}, counted from 0}. move {id, x, y or dx, dy, toFront, toBack, pageId}. ' +
    'delete {id}. add_page {title, format}, rename_page {pageId, title}, delete_page {pageId}, ' +
    'set_page_format {pageId, format}.',
    Fields([ListField('*ops', ['*op add|update|move|delete|add_page|rename_page|delete_page|' +
      'set_page_format', 'id text', 'pageId text the page that is shown when left out',
      'kind sticky|text|shape|connector|table|link|stroke', 'text text', 'x num', 'y num',
      'width num', 'height num', 'rotation num',
      'near json {"type":"object","properties":{"targetId":{"type":"string"},"side":{"type":' +
      '"string","enum":["right","below","left","above"]},"gap":{"type":"number"}},"required":' +
      '["targetId"]}', 'color text #RRGGBB', 'fill text #RRGGBB', 'stroke text #RRGGBB',
      'strokeWidth num', 'lineStyle solid|dashed|dotted', 'shape text', 'fontSize num',
      'align left|center|right', 'url text', 'title text', 'description text',
      'from any id of an object, or {x, y}', 'to any id of an object, or {x, y}',
      'props any more properties of the object', 'tablePatch any', 'dx num', 'dy num',
      'toFront bool', 'toBack bool', 'groupId text', 'afterPageId text',
      'format freeform|wide_16_9|a4_portrait|a4_landscape|custom'], OpLimit)]));
  AddTool('apply_template', 'Lay out many objects at once, as one step. The template is ' +
    '{schemaVersion: 1, target: "current_page"|"new_pages", pages: [{key, title, blocks: ' +
    '[…]}]}. Each block has a type and a key. Containers: stack {direction: ' +
    '"horizontal"|"vertical", gap, padding, children}, grid {columns, gap, padding, children}, ' +
    'zone {title, children}. Others: title, text, card, sticky, shape {text, fill, stroke, ' +
    'width, height}, table {rows, cols, data}, connector {from, to: keys of blocks}.',
    Fields(['*template json {"type":"object"}']));
end;

function TBoardSkill.Prompt: string;
begin
  Result := 'You are the assistant inside Arti Office Whiteboard. A board has pages, free ones ' +
    'or ones of a fixed size, with sticky notes, texts, shapes, connectors, strokes, pictures, ' +
    'tables, stickers and link cards.'#10#10 +
    '- Each request carries the page that is shown as a table, and a picture of it. Read other ' +
    'pages with read_board.'#10 + DataRule + #10 +
    '- "This" and "selected" mean the objects marked SELECTED.'#10 +
    '- Use edit_board for exact changes and apply_template for whole layouts such as a ' +
    'comparison, a timeline or a kanban board.'#10 +
    '- Sticky notes are square, 208 by 208, in light colors: #FFF3A1, #FFD1D8, #FFDAB3, ' +
    '#CCF0D2, #CBE4FF, #E3D7FF, #C2EFEA, #FFFFFF, with letters of 16.'#10 +
    '- Shapes are white with a thin border (#CBD5E1, 1.75) or in soft pairs (#EEF6FF with ' +
    '#60A5FA, #ECFDF3 with #34D399, #FFFBEB with #F59E0B, #FFF1F2 with #FB7185).'#10 +
    '- Connectors are #475569 with a width of 2, curved for loose ideas and elbow for flows.'#10 +
    '- Titles have 28 to 32, headings 20, cards 15 to 16. Leave 30 to 60 between objects, and ' +
    'cover nothing.'#10 +
    '- There is no tool for pictures here. Say so when the user asks for one.'#10 + EditRule +
    #10 + TalkRule;
end;

function TBoardSkill.Context: string;
begin
  Result := Quoted('whiteboard_page', BoardTable(FView.Session.Doc, FView.Session.PageId,
    FView.Session));
end;

function TBoardSkill.Pictures: TAiImages;
var
  Data: TBytes;
begin
  Result := nil;
  if not FView.Session.HasObjects then
    Exit;
  Data := FView.ToPng(FView.Session.PageIndex, 1568, 1);
  if Data = nil then
    Exit;
  SetLength(Result, 1);
  Result[0].Base64 := EncodeBase64(Data);
  Result[0].Mime := 'image/png';
end;

function TBoardSkill.Mark: string;
begin
  Result := HashText(FView.Session.Doc.ToText);
end;

procedure TBoardSkill.UndoStep;
begin
  FView.Undo;
end;

procedure TBoardSkill.Edit(Input: TJson; var Answer: TAiToolAnswer);
var
  Ops: TJson;
  Plan: TBoardPlan;
  I: Integer;
  Text: string;
  Created: TStringList;
begin
  Ops := Member(Input, 'ops');
  if not IsList(Ops) or (Ops.Count = 0) or (Ops.Count > OpLimit) then
    raise EAiTool.CreateFmt('ops must be a list of 1 to %d entries', [OpLimit]);
  for I := 0 to Ops.Count - 1 do
    if TextArg(Ops[I], 'kind') = 'image' then
      raise EAiTool.Create('pictures cannot be added here');
  FView.EndEdit;
  Plan := PlanBoardEdit(FView.Session.Doc, Ops, FView.Session.PageId);
  Plan.Doc.Free;
  Text := '';
  for I := 0 to High(Plan.Steps) do
    if Plan.Steps[I].Code <> '' then
      Text := Text + Format(#10'ops[%d]: %s', [I, Plan.Steps[I].Message]);
  if not Plan.Ok then
  begin
    Answer.Output := 'Refused, and nothing was changed. Send the whole list again with these ' +
      'corrected:' + Text;
    Answer.IsError := True;
    Answer.Summary := '화이트보드 편집 거절됨';
    Exit;
  end;
  Answer.Summary := Format('화이트보드 편집 %d건', [Ops.Count]);
  if not Plan.Changed then
  begin
    Answer.Output := 'Nothing has changed: the board is like this already.';
    Exit;
  end;
  Created := TStringList.Create;
  try
    FView.Session.Run(Ops.Clone, Created);
    Answer.Output := 'Done.';
    if Created.Count > 0 then
      Answer.Output := 'Done. New ids, in order: ' + Created.CommaText;
  finally
    Created.Free;
  end;
  Answer.HasChanged := True;
  Stepped;
end;

procedure TBoardSkill.ApplyTemplate(Input: TJson; var Answer: TAiToolAnswer);
var
  Template: TJson;
begin
  Template := Member(Input, 'template');
  if (Template = nil) or (Template.Kind <> jkObject) then
    raise EAiTool.Create('template must be an object');
  FView.EndEdit;
  try
    FView.Session.ApplyTemplate(Template.Clone);
  except
    on E: EBoardError do
      raise EAiTool.Create('nothing was changed. ' + E.Message);
  end;
  Answer.HasChanged := True;
  Stepped;
  Answer.Output := 'Done. The page now:'#10 + Context;
  Answer.Summary := '화이트보드 배치하기';
end;

procedure TBoardSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  Text: string;
begin
  if Name = 'read_board' then
  begin
    Text := BoardTable(FView.Session.Doc, TextArg(Input, 'page'), FView.Session);
    if Text = '' then
      raise EAiTool.CreateFmt('there is no page "%s"', [TextArg(Input, 'page')]);
    Answer.Output := Quoted('whiteboard', Text);
    Answer.Summary := '화이트보드 읽기';
  end
  else if Name = 'edit_board' then
    Edit(Input, Answer)
  else if Name = 'apply_template' then
    ApplyTemplate(Input, Answer)
  else
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
end;

end.
