{ What a model can do with a diagram: the table that it reads, and the operations of the original }
unit Office.Ai.Diagrams;

interface

uses
  SysUtils, Classes, Math, Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor,
  Office.Drawio.Style, Office.Drawio.Document, Office.DiagramView;

type
  TDiagramSkill = class(TAiEditorSkill)
  private
    FView: TOfficeDiagramView;
    { The page that was on screen when the call began }
    FPageId: string;
    function CellAt(const Id, Role: string; Kind: TCellKind): TDiagramCell;
    function DoOp(Op: TJson): string;
    function FindPage(const Name: string): Integer;
    function NewIdFor(Op: TJson): string;
    procedure GoTo_(Op: TJson; IsNeeded: Boolean = False);
    procedure Update(Op: TJson);
    procedure Delete(Op: TJson);
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: TOfficeDiagramView);
    function Prompt: string; override;
    function Context: string; override;
  end;

{ One page as text: a line for each shape and each edge. Selected is only for the page on
  screen. }
function DiagramTable(Document: TDiagramDocument; Page: Integer; IsCurrent: Boolean): string;

implementation

const
  OpNames = 'add_shape|add_edge|update|delete|add_page|rename_page|delete_page';
  LabelLimit = 80;
  OpLimit = 200;

function CellText(const Text: string): string;
begin
  Result := StringReplace(Text, '\', '\\', [rfReplaceAll]);
  Result := StringReplace(Result, #10, '\n', [rfReplaceAll]);
  Result := StringReplace(Result, '|', '\|', [rfReplaceAll]);
  if Length(UnicodeString(Result)) > LabelLimit then
    Result := string(Copy(UnicodeString(Result), 1, LabelLimit - 1)) + '…';
end;

function LabelOf(Cell: TDiagramCell): string;
begin
  Result := LabelToText(Cell.Value, HasHtmlLabel(Cell.Style));
end;

{ The label of an edge can be a cell of its own. }
function IsEdgeLabel(Page: TDiagramPage; Cell: TDiagramCell): Boolean;
var
  Parent: TDiagramCell;
begin
  Parent := Page.Find(Cell.Parent);
  Result := (Cell.Kind = ckVertex) and (Parent <> nil) and (Parent.Kind = ckEdge);
end;

function DiagramTable(Document: TDiagramDocument; Page: Integer; IsCurrent: Boolean): string;
var
  APage: TDiagramPage;
  Cell, Parent: TDiagramCell;
  I, J, Shapes, Edges: Integer;
  ShapeLines, EdgeLines, Text, Shape: string;

  function ParentText: string;
  begin
    Parent := APage.Find(Cell.Parent);
    if (Parent = nil) or (Parent.Kind = ckOther) then
      Result := ''
    else
      Result := Parent.Id;
  end;

begin
  Result := 'Pages: ';
  for I := 0 to Document.PageCount - 1 do
  begin
    if I > 0 then
      Result := Result + ', ';
    Result := Result + Format('%s (%s)', [Document[I].Name, Document[I].Id]);
    if I = Document.PageIndex then
      Result := Result + ' [current]';
  end;
  APage := Document[Page];
  Shapes := 0;
  Edges := 0;
  ShapeLines := '';
  EdgeLines := '';
  for I := 0 to APage.Count - 1 do
  begin
    Cell := APage[I];
    if (Cell.Kind = ckVertex) and not IsEdgeLabel(APage, Cell) then
    begin
      Inc(Shapes);
      Shape := ShapeName(Cell.Style);
      if (Shape <> 'group') and ((StyleValue(Cell.Style, 'container') = '1') or
        (Shape = 'swimlane') or (Shape = 'table')) then
        Shape := 'container';
      ShapeLines := ShapeLines + #10 + CellText(Cell.Id) + ' | ' + CellText(LabelOf(Cell)) +
        ' | ' + CellText(Shape) + ' | ' + NumberText(Cell.X) + ' | ' + NumberText(Cell.Y) +
        ' | ' + NumberText(Cell.Width) + ' | ' + NumberText(Cell.Height) + ' | ' +
        CellText(ParentText) + ' | ' + CellText(StyleValue(Cell.Style, 'fillColor')) + ' | ' +
        CellText(StyleValue(Cell.Style, 'strokeColor'));
    end
    else if Cell.Kind = ckEdge then
    begin
      Inc(Edges);
      Text := LabelOf(Cell);
      for J := 0 to APage.Count - 1 do
        if (APage[J].Kind = ckVertex) and (APage[J].Parent = Cell.Id) and
          (LabelOf(APage[J]) <> '') then
        begin
          if Text <> '' then
            Text := Text + #10;
          Text := Text + LabelOf(APage[J]);
        end;
      EdgeLines := EdgeLines + #10 + CellText(Cell.Id) + ' | ' + CellText(Text) + ' | ' +
        CellText(Cell.Source) + ' | ' + CellText(Cell.Target) + ' | ' + CellText(ParentText);
    end;
  end;
  Result := Result + #10'Page: ' + APage.Name + ' (' + APage.Id + ')'#10 +
    Format('Shapes (%d): id | label | shape | x | y | width | height | parent | fill | stroke',
    [Shapes]) + ShapeLines + #10 +
    Format('Edges (%d): id | label | source | target | parent', [Edges]) + EdgeLines;
  if IsCurrent then
  begin
    Text := '';
    for I := 0 to High(Document.Selection) do
    begin
      if I > 0 then
        Text := Text + ', ';
      Text := Text + Document.Selection[I];
    end;
    Result := Result + #10'Selected: ' + Text;
  end;
end;

{ TDiagramSkill }

constructor TDiagramSkill.Create(View: TOfficeDiagramView);
const
  PageField = 'page text id or name of the page. The page on screen when left out';
var
  Shapes: string;
  I: Integer;
begin
  inherited Create;
  FView := View;
  Shapes := '';
  for I := 0 to High(ShapeKinds) do
    Shapes := Shapes + '|' + ShapeKinds[I].Name;
  AddTool('read_diagram', 'Read one page as a table of its shapes and edges, with the list of ' +
    'pages. Changes nothing.', Fields([PageField]));
  AddTool('apply_diagram_ops', 'Change the diagram with a list of operations, applied in order ' +
    'as one step. All or nothing: when one is refused, nothing changes. Later operations see ' +
    'earlier ones. add_shape {label, x, y, id?, shape?, style?, width?, height?, parent?, page?}' +
    ': style takes the place of the style of shape. add_edge {source, target, id?, label?, ' +
    'arrow?, style?, page?}. update {id, label?, style?, x?, y?, width?, height?, page?}: style ' +
    'is merged into the one that is there, and "key=;" removes a key; edges take only label and ' +
    'style. delete {ids, page?}: also the shapes inside and the edges connected to them. ' +
    'add_page {name, id?}. rename_page {page, name}. delete_page {page}.',
    Fields([ListField('*ops', ['*op ' + OpNames, PageField,
      'id text for new elements an id that does not exist yet', 'ids texts',
      'name text', 'label text plain text; line breaks stay', 'shape ' + Copy(Shapes, 2, MaxInt),
      'style text draw.io style, "key=value;" pairs', 'x num', 'y num',
      'width num 120 for a new shape', 'height num 60 for a new shape',
      'parent text id of the group or container to put the shape in', 'source text',
      'target text', 'arrow end|none|both'], OpLimit)]));
end;

function TDiagramSkill.Prompt: string;
begin
  Result := 'You are the assistant inside Arti Office Diagram, an editor for draw.io diagrams. ' +
    'A diagram has one or more pages; a page holds shapes and edges, which connect two ' +
    'shapes.'#10#10 +
    '- You never see a picture of the diagram; you read it as text. Each request carries the ' +
    'page on screen: one line per shape and one per edge, and "Selected:" with the ids the user ' +
    'has selected. "This" and "the selected shape" mean those ids. Labels are shortened to 80 ' +
    'characters, and "\n" is a line break. read_diagram reads another page, or this one ' +
    'again.'#10 +
    DataRule + #10 +
    '- x and y are the top left corner; x grows to the right and y downward. A shape with a ' +
    'parent is placed relative to that parent. A new shape is 120 wide and 60 high unless you ' +
    'say otherwise. Leave 40 to 80 units between shapes, let the flow go down or to the right, ' +
    'and place new shapes where they do not overlap others.'#10 +
    '- Give new shapes an id and connect them with add_edge in the same call. Use as few calls ' +
    'as you can.'#10 +
    '- One call is one step the user can undo, and your whole turn can be taken back from the ' +
    'panel. Do not ask for confirmation before ordinary edits. When a call is refused, fix the ' +
    'operations named in the reasons and send the whole list again.'#10 +
    '- Style examples: fillColor=#dae8fc;strokeColor=#6c8ebf; rounded=1; dashed=1; ' +
    'fontSize=14;'#10 +
    '- For a flowchart or a similar drawing, plan rows and columns first so that lines do not ' +
    'cross: rhombus for decisions, rounded for start and end, and a label on each branch.'#10 +
    TalkRule;
end;

function TDiagramSkill.Context: string;
begin
  Result := Quoted('diagram_page', DiagramTable(FView.Document, FView.PageIndex, True));
end;

function TDiagramSkill.Mark: string;
begin
  Result := HashText(FView.Document.ToXml);
end;

procedure TDiagramSkill.UndoStep;
begin
  FView.Undo;
end;

function TDiagramSkill.FindPage(const Name: string): Integer;
var
  I, Found: Integer;
begin
  for I := 0 to FView.Document.PageCount - 1 do
    if FView.Document[I].Id = Name then
      Exit(I);
  Result := -1;
  Found := 0;
  for I := 0 to FView.Document.PageCount - 1 do
    if FView.Document[I].Name = Name then
    begin
      Result := I;
      Inc(Found);
    end;
  if Found = 0 then
    raise EAiTool.CreateFmt('there is no page "%s"', [Name]);
  if Found > 1 then
    raise EAiTool.CreateFmt('%d pages are named "%s"; use the id', [Found, Name]);
end;

procedure TDiagramSkill.GoTo_(Op: TJson; IsNeeded: Boolean);
begin
  if IsNeeded then
    NeedText(Op, 'page');
  FView.Document.PageIndex := FindPage(TextArg(Op, 'page', FPageId));
end;

function TDiagramSkill.NewIdFor(Op: TJson): string;
var
  I: Integer;
begin
  Result := Trim(TextArg(Op, 'id'));
  if Result = '' then
    Exit;
  for I := 0 to FView.Document.PageCount - 1 do
    if (FView.Document[I].Id = Result) or (FView.Document[I].IndexOf(Result) >= 0) then
      raise EAiTool.CreateFmt('id "%s" already exists in the diagram', [Result]);
end;

function TDiagramSkill.CellAt(const Id, Role: string; Kind: TCellKind): TDiagramCell;
begin
  Result := FView.Document.Page.Find(Id);
  if Result = nil then
    raise EAiTool.CreateFmt('%s "%s" is not on page %s', [Role, Id, FView.Document.Page.Name]);
  if (Result.Kind = ckOther) or ((Kind <> ckOther) and (Result.Kind <> Kind)) then
    raise EAiTool.CreateFmt('%s "%s" is not a shape', [Role, Id]);
end;

function SizeArg(Op: TJson; const Key: string; Default: Double): Double;
begin
  Result := NumberArg(Op, Key, Default);
  if HasArg(Op, Key) and (Result <= 0) then
    raise EAiTool.Create(Key + ' must be greater than 0');
end;

procedure CheckStyle(const Style: string);
begin
  if (Pos('<', Style) > 0) or ((Style <> '') and (Pos('=', Style) = 0) and
    (Pos(';', Style) = 0)) then
    raise EAiTool.Create('style must be key=value; pairs');
end;

procedure TDiagramSkill.Update(Op: TJson);
var
  Cell: TDiagramCell;
  Id, Style, Text: string;
  HasBox: Boolean;
begin
  Id := NeedText(Op, 'id');
  Cell := CellAt(Id, 'cell', ckOther);
  HasBox := HasArg(Op, 'x') or HasArg(Op, 'y') or HasArg(Op, 'width') or HasArg(Op, 'height');
  if (Cell.Kind = ckEdge) and HasBox then
    raise EAiTool.CreateFmt('"%s" is an edge; it takes only label and style', [Id]);
  if not HasBox and not HasArg(Op, 'label') and not HasArg(Op, 'style') then
    raise EAiTool.CreateFmt('update of "%s" changes nothing', [Id]);
  Style := Cell.Style;
  if HasArg(Op, 'style') then
  begin
    CheckStyle(TextArg(Op, 'style'));
    Style := MergeStyle(Style, TextArg(Op, 'style'));
  end;
  Text := TextToLabel(TextArg(Op, 'label'), HasHtmlLabel(Style));
  if HasBox then
    FView.Document.SetBox(Id, NumberArg(Op, 'x', Cell.X), NumberArg(Op, 'y', Cell.Y),
      SizeArg(Op, 'width', Cell.Width), SizeArg(Op, 'height', Cell.Height));
  if HasArg(Op, 'style') then
    FView.Document.SetStyle(Id, Style);
  if HasArg(Op, 'label') then
    FView.Document.SetValue(Id, Text);
end;

procedure TDiagramSkill.Delete(Op: TJson);
var
  Ids: TCellIds;
  Given: TStringArray;
  I: Integer;
  IsGrowing: Boolean;
  Cell: TDiagramCell;
begin
  Given := TextsArg(Op, 'ids');
  if Given = nil then
    raise EAiTool.Create('ids must have at least one id');
  Ids := nil;
  for I := 0 to High(Given) do
  begin
    CellAt(Given[I], 'cell', ckOther);
    AddId(Ids, Given[I]);
  end;
  { Everything inside, and the edges that end there }
  repeat
    IsGrowing := False;
    for I := 0 to FView.Document.Page.Count - 1 do
    begin
      Cell := FView.Document.Page[I];
      if HasId(Ids, Cell.Id) then
        Continue;
      if HasId(Ids, Cell.Parent) or ((Cell.Kind = ckEdge) and (HasId(Ids, Cell.Source) or
        HasId(Ids, Cell.Target))) then
      begin
        AddId(Ids, Cell.Id);
        IsGrowing := True;
      end;
    end;
  until not IsGrowing;
  FView.Document.RemoveCells(Ids);
end;

function TDiagramSkill.DoOp(Op: TJson): string;
var
  Name, Style, Parent, Arrow, Id: string;
  I: Integer;
  Doc: TDiagramDocument;
begin
  Result := '';
  Doc := FView.Document;
  Name := NeedText(Op, 'op');
  if Name = 'add_page' then
  begin
    Id := NewIdFor(Op);
    I := Doc.AddPage(NeedText(Op, 'name'));
    if Id <> '' then
      Doc[I].Id := Id;
    { What follows without a page still means the one on screen. }
    Exit(Doc[I].Id);
  end;
  GoTo_(Op, (Name = 'rename_page') or (Name = 'delete_page'));
  if Name = 'add_shape' then
  begin
    Style := TextArg(Op, 'style');
    CheckStyle(Style);
    if Style = '' then
    begin
      for I := 0 to High(ShapeKinds) do
        if ShapeKinds[I].Name = TextArg(Op, 'shape', 'rectangle') then
          Style := ShapeKinds[I].Style;
      if Style = '' then
        raise EAiTool.CreateFmt('there is no shape "%s"', [TextArg(Op, 'shape')]);
    end;
    Parent := TextArg(Op, 'parent');
    if Parent <> '' then
      CellAt(Parent, 'parent', ckVertex)
    else
      Parent := Doc.NeedLayer;
    if not HasArg(Op, 'x') or not HasArg(Op, 'y') or not HasArg(Op, 'label') then
      raise EAiTool.Create('add_shape needs label, x and y');
    Result := Doc.AddVertex(Parent, TextToLabel(TextArg(Op, 'label'), HasHtmlLabel(Style)),
      Style, NumberArg(Op, 'x', 0), NumberArg(Op, 'y', 0), SizeArg(Op, 'width', 120),
      SizeArg(Op, 'height', 60), NewIdFor(Op));
  end
  else if Name = 'add_edge' then
  begin
    CellAt(NeedText(Op, 'source'), 'source', ckVertex);
    CellAt(NeedText(Op, 'target'), 'target', ckVertex);
    Style := TextArg(Op, 'style');
    CheckStyle(Style);
    Arrow := TextArg(Op, 'arrow');
    if (Style = '') and (Arrow = '') then
      Arrow := 'end';
    if Style = '' then
      Style := EdgeStyleText;
    if Arrow = 'end' then
      Style := MergeStyle(Style, 'startArrow=none;endArrow=classic;')
    else if Arrow = 'none' then
      Style := MergeStyle(Style, 'startArrow=none;endArrow=none;')
    else if Arrow = 'both' then
      Style := MergeStyle(Style, 'startArrow=classic;endArrow=classic;')
    else if Arrow <> '' then
      raise EAiTool.Create('arrow must be end, none or both');
    Result := Doc.AddEdge(Doc.NeedLayer, TextToLabel(TextArg(Op, 'label'), HasHtmlLabel(Style)),
      Style, TextArg(Op, 'source'), TextArg(Op, 'target'), NewIdFor(Op));
  end
  else if Name = 'update' then
    Update(Op)
  else if Name = 'delete' then
    Delete(Op)
  else if Name = 'rename_page' then
    Doc.RenamePage(Doc.PageIndex, NeedText(Op, 'name'))
  else if Name = 'delete_page' then
  begin
    if Doc.PageCount = 1 then
      raise EAiTool.Create('the last remaining page cannot be deleted');
    if Doc.Page.Id = FPageId then
      FPageId := '';
    Doc.RemovePage(Doc.PageIndex);
    if FPageId = '' then
      FPageId := Doc[Min(Doc.PageIndex, Doc.PageCount - 1)].Id;
  end
  else
    raise EAiTool.CreateFmt('unknown op "%s"', [Name]);
end;

procedure TDiagramSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  Page, Done, I: Integer;
  Before: string;
begin
  FView.EndEdit;
  if Name = 'read_diagram' then
  begin
    Page := FView.PageIndex;
    if TextArg(Input, 'page') <> '' then
      Page := FindPage(TextArg(Input, 'page'));
    Answer.Output := Quoted('diagram_page', DiagramTable(FView.Document, Page,
      Page = FView.PageIndex));
    Answer.Summary := '페이지 읽기: ' + FView.Document[Page].Name;
    Exit;
  end;
  if Name <> 'apply_diagram_ops' then
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
  Before := Mark;
  FPageId := FView.Document.Page.Id;
  FView.Document.BeginEdit;
  try
    Answer := RunEdits(Input, 'ops', OpLimit, DoOp, Done);
    if Done < Input.Find('ops').Count then
    begin
      FView.Document.CancelEdit;
      Answer.Output := 'Refused, and nothing was changed. Send the whole list again with these ' +
        'corrected:'#10 + Answer.Output;
      Answer.IsError := True;
      Answer.HasChanged := False;
      Answer.Summary := '다이어그램 편집 거절됨';
      Exit;
    end;
    for I := 0 to FView.Document.PageCount - 1 do
      if FView.Document[I].Id = FPageId then
        FView.Document.PageIndex := I;
  except
    FView.Document.CancelEdit;
    raise;
  end;
  FView.Document.EndEdit;
  Answer.HasChanged := Mark <> Before;
  if Answer.HasChanged then
    Stepped;
  Answer.Summary := Format('다이어그램 편집 %d건', [Done]);
end;

end.
