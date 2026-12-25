{ What a model can do with a presentation }
unit Office.Ai.Slides;

interface

uses
  SysUtils, Classes, Math, Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor,
  Office.Slide.Shapes, Office.Slide.Theme, Office.Slide.Reader, Office.Slide.Nodes, Office.Slide.Document,
  Office.SlideView;

type
  TSlideSkill = class(TAiEditorSkill)
  private
    FView: TSlideView;
    function Doc: TSlideDocument;
    function DoOp(Op: TJson): string;
    function ItemArg(Op: TJson; const Key: string = 'id'): TSlideItem;
    function LayoutArg(Op: TJson): TSlideLayoutInfo;
    procedure GoToSlide(Op: TJson; const Key: string = 'slide');
    procedure FormatText(Op: TJson);
    procedure FormatShape(Op: TJson);
    procedure SelectText(Op: TJson; Item: TSlideItem);
    procedure PutText(Item: TSlideItem; Row, Cell: Integer; const Text: string);
    function FirstWith(const Holders: array of string): TSlideItem;
    function NewId: string;
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: TSlideView);
    function Prompt: string; override;
    function Context: string; override;
  end;

{ The items of a slide as lines, with places in points }
function SlideAsText(Document: TSlideDocument; Index: Integer): string;

implementation

const
  OpLimit = 100;

function Points(Value: Double): string;
begin
  Result := IntToStr(Round(Value / EmuPerPoint));
end;

function ColorText(Color: TSlideColor): string;
begin
  Result := '#' + IntToHex(Color and $FFFFFF, 6);
end;

function OneLine(const Text: string): string;
begin
  Result := StringReplace(Text, #13, '', [rfReplaceAll]);
  Result := StringReplace(Result, #10, '\n', [rfReplaceAll]);
  Result := StringReplace(Result, #11, '\v', [rfReplaceAll]);
end;

function BodyText(const Body: TSlideBody): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Body.Paragraphs) do
  begin
    if I > 0 then
      Result := Result + '\n';
    Result := Result + OneLine(TextOfParagraph(Body.Paragraphs[I]));
  end;
end;

function SlideAsText(Document: TSlideDocument; Index: Integer): string;
const
  Kinds: array[TSlideItemKind] of string = ('shape', 'picture', 'group', 'table', 'chart',
    'object', 'hidden');
var
  Lines: string;

  procedure Put(Item: TSlideItem; const Before: string);
  var
    I, J: Integer;
    Line: string;
  begin
    if Item.Kind = ikHidden then
      Exit;
    Line := Before + Item.Id + ' | ' + Kinds[Item.Kind];
    if Item.Holder <> '' then
      Line := Line + ' ' + Item.Holder
    else if Item.IsTextBox then
      Line := Line + ' textbox'
    else if (Item.Kind = ikShape) and (Item.Preset <> '') then
      Line := Line + ' ' + Item.Preset;
    Line := Line + Format(' | %s, %s, %s x %s', [Points(Item.X), Points(Item.Y),
      Points(Item.Width), Points(Item.Height)]);
    if Item.Rotation <> 0 then
      Line := Line + ' turned ' + NumberText(Item.Rotation);
    Line := Line + ' |';
    if Item.Fill.Kind = fkSolid then
      Line := Line + ' fill ' + ColorText(Item.Fill.Color);
    if (Length(Item.Body.Paragraphs) > 0) and (Length(Item.Body.Paragraphs[0].Runs) > 0) then
      Line := Line + ' ' + NumberText(Item.Body.Paragraphs[0].Runs[0].Size) + 'pt';
    Line := Line + ' | ';
    if Item.Kind = ikShape then
      Line := Line + BodyText(Item.Body)
    else
      Line := Line + OneLine(Trim(Item.Name + ' ' + Item.Description));
    Lines := Lines + Line + #10;
    if Item.Kind = ikTable then
      for I := 0 to High(Item.Rows) do
      begin
        Line := Before + '  row ' + IntToStr(I + 1) + ':';
        for J := 0 to High(Item.Rows[I]) do
          if Item.Rows[I][J].Merged then
            Line := Line + ' | (merged)'
          else
            Line := Line + ' | ' + BodyText(Item.Rows[I][J].Body);
        Lines := Lines + Line + #10;
      end;
    for I := 0 to Item.Count - 1 do
      Put(Item[I], Before + '  ');
  end;

var
  I: Integer;
begin
  Lines := '';
  for I := 0 to Document[Index].Items.Count - 1 do
    Put(Document[Index].Items[I], '');
  Result := Format('Slide %d', [Index + 1]);
  if Document[Index].IsHidden then
    Result := Result + ' (hidden)';
  Result := Result + ', layout ' + QuoteJson(Document.LayoutOf(Index)) + #10 +
    'id | kind | left, top, width x height | look | text'#10 + TrimRight(Lines);
end;

constructor TSlideSkill.Create(View: TSlideView);
begin
  inherited Create;
  FView := View;
  AddTool('read_slides', 'Read all that is on some slides: the id, kind, place and text of ' +
    'every item. Places are in points from the top left corner.', Fields([
    '*first int number of the slide, from 1', 'last int']));
  AddTool('apply_ops', 'Change the presentation with a list of operations, in order, as one ' +
    'step. Slides are numbered from 1, as they are when the operation runs. add_slide {after?, ' +
    'layout?, title?, body?}: body is a list of lines for the text of the layout; the new ' +
    'slide becomes the current one, so operations without slide work on it. duplicate_slide, ' +
    'delete_slide {slide}. move_slide {slide, to}. set_text {id, text, row?, column?}: every ' +
    'line is a paragraph. replace_text {find, replace}: in all slides. add_text {x, y, width, ' +
    'height, text}, add_shape {shape, x, y, width, height, text?, fill?}, add_table {x, y, ' +
    'width, height, rows}; these return the id of the new item. format_text {id, row?, ' +
    'column?, bold?, italic?, underline?, strike?, size?, font?, color?, align?, bullets?, ' +
    'line_spacing?}. format_shape {id, x?, y?, width?, height?, rotation?, fill?, line?, ' +
    'line_width?}. delete {ids}. order {id, to: front|back}. set_background {color, all?}.',
    Fields([ListField('*ops', ['*op add_slide|duplicate_slide|delete_slide|move_slide|' +
      'set_text|replace_text|add_text|add_shape|add_table|format_text|format_shape|delete|' +
      'order|set_background', 'slide int the current one when left out', 'after int',
      'to any', 'layout text name of a layout', 'title text', 'body texts', 'id text',
      'ids texts', 'text text', 'row int from 1', 'column int from 1', 'find text',
      'replace text', 'x num', 'y num', 'width num', 'height num',
      'shape text rect, roundRect, ellipse, triangle, diamond, rightArrow, chevron, line, ' +
      'homePlate, hexagon, wedgeRoundRectCallout and the other names of the file format',
      'rows any a list of rows with a list of texts each', 'bold bool', 'italic bool',
      'underline bool', 'strike bool', 'size num points', 'font text', 'color text #RRGGBB',
      'align left|center|right|justify', 'bullets none|bullets|numbers',
      'line_spacing num per cent', 'rotation num degrees', 'fill text? #RRGGBB, null for none',
      'line text? #RRGGBB, null for none', 'line_width num points', 'all bool'], OpLimit)]));
end;

function TSlideSkill.Doc: TSlideDocument;
begin
  Result := FView.Document;
end;

function TSlideSkill.Prompt: string;
begin
  Result := 'You are the assistant inside Arti Office Slides, an editor for PowerPoint ' +
    'presentations. You read slides as text and change them with tools; you never see a ' +
    'picture of them.'#10#10 +
    '- Each request carries the titles of all slides, all items of the current one, and what ' +
    'the user has selected. Read other slides with read_slides before you change or judge ' +
    'them.'#10 + DataRule + #10 +
    '- "This" and "here" mean the current slide, or what is selected on it.'#10 +
    '- Keep the look of the presentation: use its layouts, colors and sizes. Put titles and ' +
    'points into the placeholders of a layout instead of new boxes.'#10 +
    '- Mind the room: at 18 points a line of 600 points width holds about 35 Korean or 60 ' +
    'Latin letters, and takes 1.2 times its size in height. Nothing may leave the slide or ' +
    'cover something else. Leave 36 points at the edges.'#10 +
    '- A good slide has one message as its title, and at most five short points, a table, or ' +
    'shapes that show how things belong together. Plan the slides of a new presentation first, ' +
    'then add a few in each call.'#10 +
    '- There is no tool for charts, pictures, animations and notes here. Say so when the user ' +
    'asks for one.'#10 +
    '- Never invent facts or numbers.'#10 + EditRule + #10 + TalkRule;
end;

function TSlideSkill.FirstWith(const Holders: array of string): TSlideItem;
var
  I, J: Integer;
begin
  Result := nil;
  for I := 0 to Doc[Doc.Current].Items.Count - 1 do
    for J := 0 to High(Holders) do
      if (Doc[Doc.Current].Items[I].Holder = Holders[J]) and
        (Doc[Doc.Current].Items[I].Kind = ikShape) then
        Exit(Doc[Doc.Current].Items[I]);
end;

function TSlideSkill.Context: string;
var
  I, J: Integer;
  Text, Title: string;
  Layouts: TSlideLayouts;
begin
  Text := '';
  for I := 0 to Doc.SlideCount - 1 do
  begin
    if I >= 200 then
    begin
      Text := Text + '…'#10;
      Break;
    end;
    Title := '';
    for J := 0 to Doc[I].Items.Count - 1 do
      if (Title = '') and (Doc[I].Items[J].Kind = ikShape) then
        Title := ShortLine(BodyText(Doc[I].Items[J].Body), 60);
    Text := Text + Format('%d. %s'#10, [I + 1, Title]);
  end;
  Result := Format('The presentation has %d slides of %s x %s points. The current one is %d.'#10,
    [Doc.SlideCount, Points(Doc.Width), Points(Doc.Height), Doc.Current + 1]) +
    Quoted('titles', TrimRight(Text));
  if Doc.SlideCount > 0 then
    Result := Result + #10 + Quoted('current_slide', SlideAsText(Doc, Doc.Current));
  Text := '';
  for I := 0 to High(Doc.Selected) do
    if Doc[Doc.Current].Find(Doc.Selected[I]) <> nil then
      Text := Text + ' ' + Doc[Doc.Current].Find(Doc.Selected[I]).Id;
  if Text <> '' then
    Result := Result + #10'Selected items:' + Text;
  if Doc.HasCaret and Doc.HasTextSelection then
    Result := Result + #10 + Quoted('selection', CutText(Doc.SelectedText, 4000));
  Layouts := Doc.Layouts;
  Text := '';
  for I := 0 to High(Layouts) do
    Text := Text + ', ' + QuoteJson(Layouts[I].Name);
  Result := Result + #10'Layouts: ' + Copy(Text, 3, MaxInt);
end;

function TSlideSkill.Mark: string;
begin
  Result := IntToStr(Doc.Version);
end;

procedure TSlideSkill.UndoStep;
begin
  Doc.Undo;
end;

procedure TSlideSkill.GoToSlide(Op: TJson; const Key: string);
var
  Index: Integer;
begin
  Index := IntArg(Op, Key, Doc.Current + 1);
  if (Index < 1) or (Index > Doc.SlideCount) then
    raise EAiTool.CreateFmt('there is no slide %d: there are %d', [Index, Doc.SlideCount]);
  if Index - 1 <> Doc.Current then
    Doc.Current := Index - 1;
end;

function TSlideSkill.ItemArg(Op: TJson; const Key: string): TSlideItem;
var
  Id: string;

  function Look(Item: TSlideItem): TSlideItem;
  var
    I: Integer;
  begin
    if (Item.Id = Id) and (Item.Kind <> ikHidden) then
      Exit(Item);
    Result := nil;
    for I := 0 to Item.Count - 1 do
    begin
      Result := Look(Item[I]);
      if Result <> nil then
        Exit;
    end;
  end;

var
  I: Integer;
begin
  Id := NeedText(Op, Key);
  for I := 0 to Doc[Doc.Current].Items.Count - 1 do
  begin
    Result := Look(Doc[Doc.Current].Items[I]);
    if Result <> nil then
      Exit;
  end;
  raise EAiTool.CreateFmt('there is no item %s on slide %d', [Id, Doc.Current + 1]);
end;

function TSlideSkill.LayoutArg(Op: TJson): TSlideLayoutInfo;
var
  Layouts: TSlideLayouts;
  Name: string;
  I: Integer;
begin
  Layouts := Doc.Layouts;
  if Layouts = nil then
    raise EAiTool.Create('the presentation has no layouts');
  Name := TextArg(Op, 'layout');
  if Name = '' then
  begin
    if HasArg(Op, 'body') then
      for I := 0 to High(Layouts) do
        if (Pos('Title and Content', Layouts[I].Name) > 0) or
          (Pos('제목 및 내용', Layouts[I].Name) > 0) then
          Exit(Layouts[I]);
    { The second one has a title and a text in nearly all other presentations. }
    if HasArg(Op, 'body') and (Length(Layouts) > 1) then
      Exit(Layouts[1]);
    if Doc.SlideCount > 0 then
      for I := 0 to High(Layouts) do
        if Layouts[I].Name = Doc.LayoutOf(Doc.Current) then
          Exit(Layouts[I]);
    Exit(Layouts[0]);
  end;
  for I := 0 to High(Layouts) do
    if SameText(Layouts[I].Name, Name) then
      Exit(Layouts[I]);
  raise EAiTool.CreateFmt('there is no layout "%s"', [Name]);
end;

function TSlideSkill.NewId: string;
begin
  Result := '';
  if Doc.SelectedItem <> nil then
    Result := 'id ' + Doc.SelectedItem.Id;
end;

procedure TSlideSkill.PutText(Item: TSlideItem; Row, Cell: Integer; const Text: string);
var
  First, Last: TTextPlace;
  Body: TSlideBody;
  Clean: string;
begin
  First := TextPlace(Item.Path, 0, 0, Row, Cell);
  if not Doc.BodyAt(First, Body) then
    raise EAiTool.CreateFmt('item %s holds no text', [Item.Id]);
  Last := First;
  Last.Para := Max(0, High(Body.Paragraphs));
  Last.Offset := 0;
  if Body.Paragraphs <> nil then
    Last.Offset := Doc.ParagraphLength(Last);
  Doc.SetCaret(First);
  Doc.SetCaret(Last, True);
  Clean := StringReplace(Text, #13, '', [rfReplaceAll]);
  if Clean = '' then
  begin
    if Doc.HasTextSelection then
      Doc.Erase(True, False);
  end
  else
    Doc.TypeText(Clean, ekOther);
  Doc.LeaveText;
end;

procedure TSlideSkill.SelectText(Op: TJson; Item: TSlideItem);
var
  First, Last: TTextPlace;
  Body: TSlideBody;
  Row, Cell: Integer;
begin
  Row := IntArg(Op, 'row', 0) - 1;
  Cell := IntArg(Op, 'column', 0) - 1;
  if (Item.Kind = ikTable) and ((Row < 0) or (Cell < 0)) then
    raise EAiTool.Create('a table needs row and column');
  if Item.Kind <> ikTable then
  begin
    Row := -1;
    Cell := -1;
  end;
  First := TextPlace(Item.Path, 0, 0, Row, Cell);
  if not Doc.BodyAt(First, Body) then
    raise EAiTool.CreateFmt('item %s has no text there', [Item.Id]);
  Last := First;
  Last.Para := Max(0, High(Body.Paragraphs));
  if Body.Paragraphs <> nil then
    Last.Offset := Doc.ParagraphLength(Last);
  Doc.SetCaret(First);
  Doc.SetCaret(Last, True);
end;

procedure TSlideSkill.FormatText(Op: TJson);
const
  Switches: array[TRunSwitch] of string = ('bold', 'italic', 'underline', 'strike');
var
  Run: TRunChange;
  Para: TParaChange;
  Each: TRunSwitch;
  HasPara: Boolean;
  Text: string;
begin
  SelectText(Op, ItemArg(Op));
  Run := Default(TRunChange);
  for Each := Low(Each) to High(Each) do
    if HasArg(Op, Switches[Each]) then
      if BoolArg(Op, Switches[Each]) then
        Run.Switches[Each] := tsYes
      else
        Run.Switches[Each] := tsNo;
  if HasArg(Op, 'size') then
    Run.Size := EnsureRange(NumberArg(Op, 'size', 18), 1, 4000);
  Run.Font := TextArg(Op, 'font');
  if HasArg(Op, 'color') then
    Run.Color := $FF000000 or LongWord(StrToInt('$' + ColorArg(Op, 'color')));
  if not Run.IsEmpty then
    Doc.FormatText(Run);
  Para := Default(TParaChange);
  HasPara := False;
  if HasArg(Op, 'align') then
  begin
    Text := TextArg(Op, 'align');
    if Text = 'center' then
      Para.Align := saCenter
    else if Text = 'right' then
      Para.Align := saRight
    else if Text = 'justify' then
      Para.Align := saJustify
    else
      Para.Align := saLeft;
    HasPara := True;
  end;
  if HasArg(Op, 'line_spacing') then
  begin
    Para.LinePercent := EnsureRange(NumberArg(Op, 'line_spacing', 100), 10, 1000);
    HasPara := True;
  end;
  if HasArg(Op, 'bullets') then
  begin
    Text := TextArg(Op, 'bullets');
    if Text = 'numbers' then
    begin
      Para.Bullet := bkNumber;
      Para.Scheme := 'arabicPeriod';
    end
    else if Text = 'bullets' then
    begin
      Para.Bullet := bkChar;
      Para.BulletText := '•';
    end
    else
      Para.Bullet := bkNone;
    HasPara := True;
  end;
  if HasPara then
    Doc.FormatParagraphs(Para)
  else if Run.IsEmpty then
    raise EAiTool.Create('format_text changes nothing');
  Doc.LeaveText;
end;

procedure TSlideSkill.FormatShape(Op: TJson);
var
  Item: TSlideItem;
  Path: TNodePath;
begin
  Item := ItemArg(Op);
  Path := Copy(Item.Path);
  if HasArg(Op, 'x') or HasArg(Op, 'y') or HasArg(Op, 'width') or HasArg(Op, 'height') or
    HasArg(Op, 'rotation') then
    Doc.SetFrame(Path, NumberArg(Op, 'x', Item.X / EmuPerPoint) * EmuPerPoint,
      NumberArg(Op, 'y', Item.Y / EmuPerPoint) * EmuPerPoint,
      Max(0, NumberArg(Op, 'width', Item.Width / EmuPerPoint) * EmuPerPoint),
      Max(0, NumberArg(Op, 'height', Item.Height / EmuPerPoint) * EmuPerPoint),
      NumberArg(Op, 'rotation', Item.Rotation), Item.FlipH, Item.FlipV);
  Doc.ClearSelection;
  Doc.Select(Path);
  if HasArg(Op, 'fill') then
    if IsNullArg(Op, 'fill') then
      Doc.SetFill(NoColor)
    else
      Doc.SetFill($FF000000 or LongWord(StrToInt('$' + ColorArg(Op, 'fill'))));
  if HasArg(Op, 'line') and IsNullArg(Op, 'line') then
    Doc.ClearStroke
  else if HasArg(Op, 'line') then
    Doc.SetStroke($FF000000 or LongWord(StrToInt('$' + ColorArg(Op, 'line'))),
      NumberArg(Op, 'line_width', 0) * EmuPerPoint)
  else if HasArg(Op, 'line_width') then
    Doc.SetStroke(NoColor, NumberArg(Op, 'line_width', 1) * EmuPerPoint);
end;

function TSlideSkill.DoOp(Op: TJson): string;
var
  Name, Text: string;
  Item: TSlideItem;
  Lines, Ids: TStringArray;
  I, J, Row, Cols: Integer;
  X, Y, W, H: Double;
  Rows: TJson;
  Paths: TNodePaths;
begin
  Result := '';
  Name := NeedText(Op, 'op');
  if Name = 'add_slide' then
  begin
    if HasArg(Op, 'after') and (IntArg(Op, 'after', 0) > 0) then
      GoToSlide(Op, 'after');
    Doc.AddSlide(LayoutArg(Op));
    if HasArg(Op, 'after') and (IntArg(Op, 'after', 0) <= 0) and (Doc.Current > 0) then
      Doc.MoveSlide(Doc.Current, 0);
    Text := TextArg(Op, 'title');
    if Text <> '' then
    begin
      Item := FirstWith(['title', 'ctrTitle']);
      if Item = nil then
        raise EAiTool.CreateFmt('slide %d was added, but its layout has no title',
          [Doc.Current + 1]);
      PutText(Item, -1, -1, Text);
    end;
    Lines := TextsArg(Op, 'body');
    if Lines <> nil then
    begin
      Item := FirstWith(['body', 'obj', 'subTitle', '']);
      if Item = nil then
        raise EAiTool.CreateFmt('slide %d was added, but its layout has no place for text',
          [Doc.Current + 1]);
      Text := Lines[0];
      for I := 1 to High(Lines) do
        Text := Text + #10 + Lines[I];
      PutText(Item, -1, -1, Text);
    end;
    Exit('slide ' + IntToStr(Doc.Current + 1));
  end;
  if Name = 'replace_text' then
  begin
    I := Doc.ReplaceAll(NeedText(Op, 'find'), TextArg(Op, 'replace'));
    if I = 0 then
      raise EAiTool.Create('the text to find is not there');
    Exit(Format('(%d replaced)', [I]));
  end;
  if (Name = 'delete_slide') or (Name = 'move_slide') then
    NeedInt(Op, 'slide');
  GoToSlide(Op);
  if (Name = 'add_text') or (Name = 'add_shape') or (Name = 'add_table') then
  begin
    X := NumberArg(Op, 'x', 36) * EmuPerPoint;
    Y := NumberArg(Op, 'y', 36) * EmuPerPoint;
    W := NumberArg(Op, 'width', 200) * EmuPerPoint;
    H := NumberArg(Op, 'height', 60) * EmuPerPoint;
    if (W < 0) or (H < 0) then
      raise EAiTool.Create('width and height must not be below 0');
    if Name = 'add_table' then
    begin
      Rows := Member(Op, 'rows');
      if not IsList(Rows) or (Rows.Count = 0) or not IsList(Rows[0]) then
        raise EAiTool.Create('rows must be a list of rows with a list of texts each');
      Cols := 1;
      for I := 0 to Rows.Count - 1 do
        if IsList(Rows[I]) then
          Cols := Max(Cols, Rows[I].Count);
      if (Rows.Count > 75) or (Cols > 30) then
        raise EAiTool.Create('this table is too large for a slide');
      Doc.AddTable(Rows.Count, Cols, X, Y, W, H);
      Result := NewId;
      Paths := Copy(Doc.Selected);
      for I := 0 to Rows.Count - 1 do
        if IsList(Rows[I]) then
          for J := 0 to Rows[I].Count - 1 do
            if Rows[I][J].Kind <> jkNull then
              if IsText(Rows[I][J]) then
                PutText(Doc[Doc.Current].Find(Paths[0]), I, J, Rows[I][J].AsString)
              else
                PutText(Doc[Doc.Current].Find(Paths[0]), I, J, Rows[I][J].ToText);
      Exit;
    end;
    if Name = 'add_text' then
      Doc.AddTextBox(X, Y, W, H)
    else
    begin
      Text := NeedText(Op, 'shape');
      for I := 1 to Length(Text) do
        if not (Text[I] in ['a'..'z', 'A'..'Z', '0'..'9']) then
          raise EAiTool.CreateFmt('unknown shape "%s"', [Text]);
      Doc.AddShape(Text, X, Y, W, H);
    end;
    Result := NewId;
    Item := Doc.SelectedItem;
    if Item = nil then
      raise EAiTool.Create('nothing was added');
    Paths := Copy(Doc.Selected);
    if HasArg(Op, 'fill') and (Name = 'add_shape') then
      if IsNullArg(Op, 'fill') then
        Doc.SetFill(NoColor)
      else
        Doc.SetFill($FF000000 or LongWord(StrToInt('$' + ColorArg(Op, 'fill'))));
    if TextArg(Op, 'text') <> '' then
      PutText(Doc[Doc.Current].Find(Paths[0]), -1, -1, TextArg(Op, 'text'));
  end
  else if Name = 'set_text' then
  begin
    Item := ItemArg(Op);
    Row := IntArg(Op, 'row', 0) - 1;
    if (Item.Kind = ikTable) and ((Row < 0) or (IntArg(Op, 'column', 0) < 1)) then
      raise EAiTool.Create('a table needs row and column');
    if Item.Kind = ikTable then
      PutText(Item, Row, IntArg(Op, 'column', 0) - 1, TextArg(Op, 'text'))
    else
      PutText(Item, -1, -1, TextArg(Op, 'text'));
  end
  else if Name = 'format_text' then
    FormatText(Op)
  else if Name = 'format_shape' then
    FormatShape(Op)
  else if Name = 'delete' then
  begin
    Ids := TextsArg(Op, 'ids');
    if Ids = nil then
      raise EAiTool.Create('ids must have at least one id');
    SetLength(Paths, Length(Ids));
    for I := 0 to High(Ids) do
    begin
      Op.Put('id', Ids[I]);
      Paths[I] := Copy(ItemArg(Op).Path);
    end;
    Doc.ClearSelection;
    for I := 0 to High(Paths) do
      Doc.Select(Paths[I], True);
    Doc.DeleteSelected;
  end
  else if Name = 'order' then
  begin
    Item := ItemArg(Op);
    Doc.ClearSelection;
    Doc.Select(Item.Path);
    if TextArg(Op, 'to') = 'back' then
      Doc.Reorder(soBack)
    else
      Doc.Reorder(soFront);
  end
  else if Name = 'duplicate_slide' then
  begin
    Doc.DuplicateSlide;
    Result := 'slide ' + IntToStr(Doc.Current + 1);
  end
  else if Name = 'delete_slide' then
  begin
    if Doc.SlideCount < 2 then
      raise EAiTool.Create('the last slide cannot be deleted');
    Doc.DeleteSlide;
  end
  else if Name = 'move_slide' then
  begin
    I := NeedInt(Op, 'to');
    if (I < 1) or (I > Doc.SlideCount) then
      raise EAiTool.CreateFmt('to must be from 1 to %d', [Doc.SlideCount]);
    Doc.MoveSlide(Doc.Current, I - 1);
  end
  else if Name = 'set_background' then
    Doc.SetBackground($FF000000 or LongWord(StrToInt('$' + ColorArg(Op, 'color'))),
      BoolArg(Op, 'all'))
  else
    raise EAiTool.CreateFmt('unknown op "%s"', [Name]);
end;

procedure TSlideSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  I, First, Last, Done: Integer;
  Text, Before: string;
begin
  if Name = 'read_slides' then
  begin
    First := NeedInt(Input, 'first');
    Last := Min(IntArg(Input, 'last', First), Doc.SlideCount);
    if (First < 1) or (First > Last) then
      raise EAiTool.CreateFmt('there is no slide %d: there are %d', [First, Doc.SlideCount]);
    Text := '';
    for I := First to Last do
    begin
      Text := Text + SlideAsText(Doc, I - 1) + #10#10;
      if (Length(Text) > 60000) and (I < Last) then
      begin
        Text := Text + Format('(cut: go on with slide %d)', [I + 1]);
        Last := I;
        Break;
      end;
    end;
    Answer.Output := Quoted('slides', TrimRight(Text));
    Answer.Summary := Format('슬라이드 읽기 (%d~%d)', [First, Last]);
  end
  else if Name = 'apply_ops' then
  begin
    Before := Mark;
    Doc.LeaveText;
    Doc.BeginGroup;
    try
      Answer := RunEdits(Input, 'ops', OpLimit, DoOp, Done);
    finally
      Doc.EndGroup;
    end;
    Doc.ClearSelection;
    Answer.HasChanged := Mark <> Before;
    if Answer.HasChanged then
      Stepped;
    Answer.Output := Answer.Output + Format(#10'There are %d slides now.', [Doc.SlideCount]);
    Answer.Summary := Format('슬라이드 편집 %d건', [Done]);
  end
  else
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
end;

end.
