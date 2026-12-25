{ What a model can do with a workbook }
unit Office.Ai.Sheets;

interface

uses
  SysUtils, Classes, Math, Office.Json, Office.Ai.Types, Office.Ai.Loop, Office.Ai.Editor,
  Office.Sheet.Types, Office.Sheet.Refs, Office.Sheet.Styles, Office.Sheet.Model,
  Office.Sheet.Package, Office.Sheet.Document, Office.SheetView;

type
  TSheetSkill = class(TAiEditorSkill)
  private
    FView: TSheetView;
    function AreaArg(Op: TJson; Sheet: Integer; const Key: string = 'range'): TCellArea;
    function DoOp(Op: TJson): string;
    function SetCells(Op: TJson; Sheet: Integer): string;
    procedure SetFormat(Op: TJson; Sheet: Integer);
    function SheetArg(Op: TJson; const Key: string = 'sheet'): Integer;
  protected
    procedure DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer); override;
    procedure UndoStep; override;
    function Mark: string; override;
  public
    constructor Create(View: TSheetView);
    function Prompt: string; override;
    function Context: string; override;
  end;

{ Cells as lines with tabs, with the name of the column above and the number of the row before.
  AsTyped shows formulas instead of results. }
function CellsAsText(Document: TSheetDocument; Sheet: Integer; Area: TCellArea;
  AsTyped: Boolean; Limit: Integer): string;
{ The workbook marks cells that the user has hidden from a model. }
function HasHiddenCells(Document: TSheetDocument): Boolean;

implementation

const
  OpLimit = 60;
  CellLimit = 20000;
  TextLimit = 60000;
  Ops = 'set_cells|fill|clear|set_format|insert_rows|insert_columns|delete_rows|' +
    'delete_columns|merge|unmerge|set_column_width|set_row_height|hide_rows|show_rows|' +
    'hide_columns|show_columns|freeze|sort|replace_text|add_sheet|rename_sheet|delete_sheet|' +
    'move_sheet';

function HasHiddenCells(Document: TSheetDocument): Boolean;
begin
  Result := Pos('IeumHide', Document.Package.Read(Document.Package.WorkbookPart)) > 0;
end;

function Lower(const Text: string): string;
begin
  Result := string(SheetLowerCase(UnicodeString(Text)));
end;

function OneCell(const Text: string): string;
begin
  Result := StringReplace(Text, #13, '', [rfReplaceAll]);
  Result := StringReplace(Result, #10, '\n', [rfReplaceAll]);
  Result := StringReplace(Result, #9, ' ', [rfReplaceAll]);
end;

function CellsAsText(Document: TSheetDocument; Sheet: Integer; Area: TCellArea;
  AsTyped: Boolean; Limit: Integer): string;
var
  Used: TCellArea;
  Row, Column: Integer;
  Line: string;
begin
  Used := Document[Sheet].UsedArea;
  Area.LastRow := Min(Area.LastRow, Max(Used.LastRow, Area.Row));
  Area.LastColumn := Min(Area.LastColumn, Max(Used.LastColumn, Area.Column));
  Result := AreaName(Area) + #10;
  for Column := Area.Column to Area.LastColumn do
    Result := Result + #9 + ColumnName(Column);
  for Row := Area.Row to Area.LastRow do
  begin
    Line := '';
    for Column := Area.Column to Area.LastColumn do
    begin
      if Column > Area.Column then
        Line := Line + #9;
      if Document[Sheet].Find(Row, Column) = nil then
        Continue;
      if AsTyped then
        Line := Line + OneCell(Document.EditText(Sheet, Row, Column))
      else
        Line := Line + OneCell(Document.ShownText(Sheet, Row, Column));
    end;
    if Trim(Line) = '' then
      Continue;
    if Length(Result) + Length(Line) > Limit then
    begin
      Result := Result + Format(#10'(cut: go on with row %d)', [Row + 1]);
      Break;
    end;
    Result := Result + #10 + IntToStr(Row + 1) + #9 + TrimRight(Line);
  end;
end;

constructor TSheetSkill.Create(View: TSheetView);
const
  SheetField = 'sheet text name of the sheet. The one on screen when left out';
begin
  inherited Create;
  FView := View;
  AddTool('read_range', 'Read cells as they are shown, or with formulas:true what is typed in ' +
    'them. The first line has the names of the columns, and each line begins with the number of ' +
    'its row; empty rows are left out.', Fields([SheetField,
    'range text like A1:F40, B:B or 3:3. All used cells when left out', 'formulas bool']));
  AddTool('find_cells', 'Find cells whose shown text or formula has this text.',
    Fields(['*text text', SheetField + ' (then all sheets are searched)']));
  AddTool('apply_operations', 'Change the workbook with a list of operations, in order, as one ' +
    'step. set_cells {range, values}: range is the first cell or the area, values a list of ' +
    'rows with a list of cells each; a text that begins with = is a formula, others are read ' +
    'as if typed, so begin a text with an apostrophe to keep it as text, such as ''007; null ' +
    'leaves a cell as it is, "" empties it. fill {range, from}: goes on from the cells of from ' +
    'into range, which holds it; formulas are copied. clear {range, what: contents|formats|all}. ' +
    'set_format {range, bold?, italic?, underline?, strike?, wrap?, size?, font?, color?, fill?, ' +
    'number_format?, align?, valign?, border?, border_color?}: null for color or fill takes it ' +
    'away. insert_rows, delete_rows {at, count?}: at is a row number. insert_columns, ' +
    'delete_columns {at, count?}: at is a letter. merge {range, center?}, unmerge {range}. ' +
    'set_column_width {range like A:C, size in letters}, set_row_height {range like 2:5, size ' +
    'in points}; size null is the usual one. hide_rows, show_rows, hide_columns, show_columns ' +
    '{range}. freeze {rows, columns}. sort {range, column, descending?, heading?}. replace_text ' +
    '{range?, find, replace}. add_sheet {name}. rename_sheet, delete_sheet {sheet, name?}. ' +
    'move_sheet {sheet, position}.',
    Fields([ListField('*operations', ['*op ' + Ops, SheetField, 'range text', 'values any',
      'from text', 'what contents|formats|all', 'at any', 'count int', 'bold bool',
      'italic bool', 'underline bool', 'strike bool', 'wrap bool', 'size num?', 'font text',
      'color text? #RRGGBB', 'fill text? #RRGGBB',
      'number_format text like #,##0 or 0.0% or yyyy-mm-dd', 'align left|center|right|general',
      'valign top|center|bottom', 'border none|all|outline|inside|left|right|top|bottom',
      'border_color text', 'center bool', 'rows int', 'columns int',
      'column text letter of the column to sort by', 'descending bool',
      'heading bool the first row is a heading and stays', 'find text', 'replace text',
      'name text', 'position int from 1'], OpLimit)]));
end;

function TSheetSkill.Prompt: string;
begin
  Result := 'You are the assistant inside Arti Office Sheets, an editor for Excel workbooks. ' +
    'You read cells and change them with tools.'#10#10 +
    '- Each request carries the list of sheets with their used area, what is selected, and the ' +
    'first rows of the sheet on screen. Read what you need before you change or judge it; never ' +
    'guess what is in a cell.'#10 +
    DataRule + #10 +
    '- "This", "here" and the like mean the selected cells.'#10 +
    '- Results that depend on other cells are formulas, not numbers that you worked out. Use ' +
    'the functions of Excel with their English names, references instead of typed numbers, and ' +
    '$ where a reference has to stay. After writing formulas, read the cells to see their ' +
    'results, and mend errors such as #REF! or #NAME?.'#10 +
    '- Put large tables in with one set_cells for the whole area, and formulas that repeat ' +
    'with one formula and fill. Keep the look of a table that is there.'#10 +
    '- Do not write over cells with content unless the user asked for that. Put new things next ' +
    'to the used area, or on a new sheet.'#10 +
    EditRule + #10 +
    '- There is no tool for charts, pivot tables, filters and conditional formats here. Say so ' +
    'when the user asks for one.'#10 + TalkRule;
end;

function TSheetSkill.Context: string;
var
  I: Integer;
  Area: TCellArea;
  Name: string;
begin
  Result := 'Sheets:';
  for I := 0 to FView.Document.SheetCount - 1 do
  begin
    Result := Result + #10'- ' + QuoteJson(FView.Document[I].State.Name) + ' used ' +
      AreaName(FView.Document[I].UsedArea);
    if FView.Document[I].State.Hidden then
      Result := Result + ' (hidden)';
    if I = FView.SheetIndex then
      Result := Result + ' (on screen)';
  end;
  Name := FView.SelectionName;
  Result := Result + #10'Selected: ' + Name;
  if ParseArea(Name, Area) then
    Result := Result + #10 + Quoted('selected_cells', CellsAsText(FView.Document,
      FView.SheetIndex, Area, True, 6000));
  Area := FView.Document[FView.SheetIndex].UsedArea;
  Area.LastRow := Min(Area.LastRow, 19);
  Area.LastColumn := Min(Area.LastColumn, 29);
  Result := Result + #10 + Quoted('first_rows', CellsAsText(FView.Document, FView.SheetIndex,
    Area, False, 6000));
end;

function TSheetSkill.Mark: string;
begin
  { Making the whole text of a large workbook would take too long. }
  Result := FView.Document.StepMark;
end;

procedure TSheetSkill.UndoStep;
begin
  FView.Undo;
end;

function TSheetSkill.SheetArg(Op: TJson; const Key: string): Integer;
var
  Name: string;
  I: Integer;
begin
  Name := TextArg(Op, Key);
  if Name = '' then
    Exit(FView.SheetIndex);
  for I := 0 to FView.Document.SheetCount - 1 do
    if SameSheetName(FView.Document[I].State.Name, Name) then
      Exit(I);
  raise EAiTool.CreateFmt('there is no sheet "%s"', [Name]);
end;

function TSheetSkill.AreaArg(Op: TJson; Sheet: Integer; const Key: string): TCellArea;
var
  Text: string;
  At: Integer;
begin
  Text := Trim(NeedText(Op, Key));
  At := LastDelimiter('!', Text);
  if At > 0 then
  begin
    if not SameSheetName(UnquoteSheet(Copy(Text, 1, At - 1)),
      FView.Document[Sheet].State.Name) then
      raise EAiTool.Create('name the sheet in "sheet", not in ' + Key);
    Delete(Text, 1, At);
  end;
  if not ParseArea(Text, Result) then
    raise EAiTool.CreateFmt('"%s" is no area like A1:C10', [Text]);
end;

function CellText(Value: TJson): string;
begin
  case Value.Kind of
    jkString: Result := Value.AsString;
    jkBoolean: Result := UpperCase(Value.ToText);
    jkNumber: Result := Value.ToText;
  else
    raise EAiTool.Create('a cell must be a text, a number, true, false or null');
  end;
end;

function TSheetSkill.SetCells(Op: TJson; Sheet: Integer): string;
var
  Area: TCellArea;
  Values, Line: TJson;
  I, J, Columns, Count: Integer;
begin
  Area := AreaArg(Op, Sheet);
  Values := Member(Op, 'values');
  if Values = nil then
    raise EAiTool.Create('values must be given');
  if not IsList(Values) then
  begin
    if Values.Kind = jkObject then
      raise EAiTool.Create('values must be a list of rows');
    FView.Document.SetTexts(Sheet, Area, CellText(Values));
    Exit('');
  end;
  Columns := 0;
  for I := 0 to Values.Count - 1 do
    if IsList(Values[I]) then
      Columns := Max(Columns, Values[I].Count)
    else
      Columns := Max(Columns, 1);
  if Values.Count * Columns > CellLimit then
    raise EAiTool.CreateFmt('one operation takes %d cells', [CellLimit]);
  if not Area.IsCell and ((Values.Count > Area.LastRow - Area.Row + 1) or
    (Columns > Area.LastColumn - Area.Column + 1)) then
    raise EAiTool.CreateFmt('values has %d rows and %d columns, which is more than %s holds',
      [Values.Count, Columns, AreaName(Area)]);
  if (Area.Row + Values.Count > MaxSheetRows) or (Area.Column + Columns > MaxSheetColumns) then
    raise EAiTool.Create('this goes over the edge of the sheet');
  Count := 0;
  FView.Document.BeginTexts(Sheet, CellArea(Area.Row, Area.Column, Area.Row +
    Max(Values.Count, 1) - 1, Area.Column + Max(Columns, 1) - 1));
  try
    for I := 0 to Values.Count - 1 do
    begin
      Line := Values[I];
      if not IsList(Line) then
      begin
        if Line.Kind <> jkNull then
        begin
          FView.Document.SetText(Sheet, Area.Row + I, Area.Column, CellText(Line));
          Inc(Count);
        end;
        Continue;
      end;
      for J := 0 to Line.Count - 1 do
        if Line[J].Kind <> jkNull then
        try
          FView.Document.SetText(Sheet, Area.Row + I, Area.Column + J, CellText(Line[J]));
          Inc(Count);
        except
          on E: Exception do
            raise EAiTool.CreateFmt('%s: %s (%d cells before it were set)',
              [CellName(Area.Row + I, Area.Column + J), E.Message, Count]);
        end;
    end;
  finally
    FView.Document.EndTexts;
  end;
  Result := Format('(%d cells)', [Count]);
end;

procedure TSheetSkill.SetFormat(Op: TJson; Sheet: Integer);
const
  Borders: array[TBorderKind] of string = ('none', 'all', 'outline', 'inside', 'left', 'right',
    'top', 'bottom');
var
  Areas: TCellAreas;
  Change: TStyleChange;
  Kind: TBorderKind;
  Color: TSheetColor;

  function TakeColor(const Key: string): TSheetColor;
  begin
    if IsNullArg(Op, Key) then
      Result := NoSheetColor
    else
      Result := RgbColor(StrToInt('$' + ColorArg(Op, Key)));
  end;

begin
  SetLength(Areas, 1);
  Areas[0] := AreaArg(Op, Sheet);
  Change.Clear;
  if HasArg(Op, 'bold') then
  begin
    Include(Change.Fields, sfBold);
    Change.Bold := BoolArg(Op, 'bold');
  end;
  if HasArg(Op, 'italic') then
  begin
    Include(Change.Fields, sfItalic);
    Change.Italic := BoolArg(Op, 'italic');
  end;
  if HasArg(Op, 'underline') then
  begin
    Include(Change.Fields, sfUnderline);
    Change.Underline := BoolArg(Op, 'underline');
  end;
  if HasArg(Op, 'strike') then
  begin
    Include(Change.Fields, sfStrike);
    Change.Strike := BoolArg(Op, 'strike');
  end;
  if HasArg(Op, 'wrap') then
  begin
    Include(Change.Fields, sfWrap);
    Change.Wrap := BoolArg(Op, 'wrap');
  end;
  if NumberArg(Op, 'size', 0) > 0 then
  begin
    Include(Change.Fields, sfFontSize);
    Change.FontSize := EnsureRange(NumberArg(Op, 'size', 11), 1, 409);
  end;
  if TextArg(Op, 'font') <> '' then
  begin
    Include(Change.Fields, sfFontName);
    Change.FontName := TextArg(Op, 'font');
  end;
  if HasArg(Op, 'color') then
  begin
    Include(Change.Fields, sfFontColor);
    Change.FontColor := TakeColor('color');
  end;
  if HasArg(Op, 'fill') then
  begin
    Include(Change.Fields, sfFill);
    Change.Fill := TakeColor('fill');
  end;
  if HasArg(Op, 'number_format') then
  begin
    Include(Change.Fields, sfNumberFormat);
    Change.NumberFormat := TextArg(Op, 'number_format', 'General');
    if Change.NumberFormat = '' then
      Change.NumberFormat := 'General';
  end;
  if HasArg(Op, 'align') then
  begin
    Include(Change.Fields, sfHorizontal);
    Change.Horizontal := TextArg(Op, 'align');
    if Change.Horizontal = 'general' then
      Change.Horizontal := '';
  end;
  if HasArg(Op, 'valign') then
  begin
    Include(Change.Fields, sfVertical);
    Change.Vertical := TextArg(Op, 'valign');
  end;
  if Change.Fields <> [] then
    FView.Document.SetStyle(Sheet, Areas, Change);
  if HasArg(Op, 'border') then
  begin
    Color := RgbColor(0);
    if TextArg(Op, 'border_color') <> '' then
      Color := TakeColor('border_color');
    for Kind := Low(Kind) to High(Kind) do
      if Borders[Kind] = TextArg(Op, 'border') then
      begin
        if Kind = bkNone then
          FView.Document.SetBorders(Sheet, Areas, Kind, SheetLine('', NoSheetColor))
        else
          FView.Document.SetBorders(Sheet, Areas, Kind, SheetLine('thin', Color));
        Exit;
      end;
    raise EAiTool.CreateFmt('unknown border "%s"', [TextArg(Op, 'border')]);
  end
  else if Change.Fields = [] then
    raise EAiTool.Create('set_format changes nothing');
end;

function TSheetSkill.DoOp(Op: TJson): string;
var
  Name, Text: string;
  Sheet, Index, Count: Integer;
  Area, Source: TCellArea;
  Areas: TCellAreas;
  Axis: TSheetAxis;
  Doc: TSheetDocument;
begin
  Result := '';
  Doc := FView.Document;
  Name := NeedText(Op, 'op');
  if Name = 'add_sheet' then
  begin
    Text := NeedText(Op, 'name');
    if SheetNameProblem(Text) <> '' then
      raise EAiTool.Create(SheetNameProblem(Text));
    for Index := 0 to Doc.SheetCount - 1 do
      if SameSheetName(Doc[Index].State.Name, Text) then
        raise EAiTool.CreateFmt('there is a sheet "%s" already', [Text]);
    Index := Doc.AddSheet;
    Doc.RenameSheet(Index, Text);
    Exit;
  end;
  if (Name = 'rename_sheet') or (Name = 'delete_sheet') or (Name = 'move_sheet') then
    NeedText(Op, 'sheet');
  Sheet := SheetArg(Op);
  if Name = 'rename_sheet' then
    Doc.RenameSheet(Sheet, NeedText(Op, 'name'))
  else if Name = 'delete_sheet' then
    Doc.DeleteSheet(Sheet)
  else if Name = 'move_sheet' then
    Doc.MoveSheet(Sheet, EnsureRange(NeedInt(Op, 'position'), 1, Doc.SheetCount) - 1)
  else if Name = 'set_cells' then
    Result := SetCells(Op, Sheet)
  else if Name = 'set_format' then
    SetFormat(Op, Sheet)
  else if Name = 'fill' then
  begin
    Area := AreaArg(Op, Sheet);
    Source := AreaArg(Op, Sheet, 'from');
    if not Area.Contains(Source.Row, Source.Column) or
      not Area.Contains(Source.LastRow, Source.LastColumn) or SameArea(Area, Source) then
      raise EAiTool.Create('range must hold from, and more');
    Doc.Fill(Sheet, Source, Area);
  end
  else if Name = 'clear' then
  begin
    SetLength(Areas, 1);
    Areas[0] := AreaArg(Op, Sheet);
    Text := TextArg(Op, 'what', 'contents');
    if Text <> 'formats' then
      Doc.ClearContents(Sheet, Areas);
    if Text <> 'contents' then
      Doc.ClearFormats(Sheet, Areas);
  end
  else if (Name = 'insert_rows') or (Name = 'delete_rows') or (Name = 'insert_columns') or
    (Name = 'delete_columns') then
  begin
    Text := NeedText(Op, 'at');
    Count := IntArg(Op, 'count', 1);
    if Copy(Name, 8, 4) = 'rows' then
    begin
      Axis := saRow;
      Index := StrToIntDef(Text, 0) - 1;
    end
    else
    begin
      Axis := saColumn;
      Index := ColumnOfName(UpperCase(Text));
    end;
    if (Index < 0) or (Count < 1) or (Count > 10000) then
      raise EAiTool.Create('at must be a row number or the letter of a column, and count at ' +
        'least 1');
    if Name[1] = 'i' then
      Doc.InsertLines(Sheet, Axis, Index, Count)
    else
      Doc.DeleteLines(Sheet, Axis, Index, Count);
  end
  else if Name = 'merge' then
    Doc.MergeCells(Sheet, AreaArg(Op, Sheet), BoolArg(Op, 'center'))
  else if Name = 'unmerge' then
    Doc.UnmergeCells(Sheet, AreaArg(Op, Sheet))
  else if Name = 'set_column_width' then
  begin
    Area := AreaArg(Op, Sheet);
    Doc.SetSize(Sheet, saColumn, Area.Column, Area.LastColumn,
      Min(NumberArg(Op, 'size', -1), 255));
  end
  else if Name = 'set_row_height' then
  begin
    Area := AreaArg(Op, Sheet);
    Doc.SetSize(Sheet, saRow, Area.Row, Area.LastRow, Min(NumberArg(Op, 'size', -1), 409));
  end
  else if (Name = 'hide_rows') or (Name = 'show_rows') then
  begin
    Area := AreaArg(Op, Sheet);
    Doc.SetHidden(Sheet, saRow, Area.Row, Area.LastRow, Name = 'hide_rows');
  end
  else if (Name = 'hide_columns') or (Name = 'show_columns') then
  begin
    Area := AreaArg(Op, Sheet);
    Doc.SetHidden(Sheet, saColumn, Area.Column, Area.LastColumn, Name = 'hide_columns');
  end
  else if Name = 'freeze' then
    Doc.Freeze(Sheet, IntArg(Op, 'rows', 0), IntArg(Op, 'columns', 0))
  else if Name = 'sort' then
  begin
    Area := AreaArg(Op, Sheet);
    Index := ColumnOfName(UpperCase(NeedText(Op, 'column')));
    if (Index < Area.Column) or (Index > Area.LastColumn) then
      raise EAiTool.Create('column must be a letter inside of range');
    Doc.SortRows(Sheet, Area, Index, BoolArg(Op, 'descending'), BoolArg(Op, 'heading', True));
  end
  else if Name = 'replace_text' then
  begin
    SetLength(Areas, 1);
    if HasArg(Op, 'range') then
      Areas[0] := AreaArg(Op, Sheet)
    else
      Areas[0] := Doc[Sheet].UsedArea;
    Count := Doc.ReplaceText(Sheet, Areas, NeedText(Op, 'find'), TextArg(Op, 'replace'));
    if Count = 0 then
      raise EAiTool.Create('the text is not there');
    Result := Format('(%d cells)', [Count]);
  end
  else
    raise EAiTool.CreateFmt('unknown op "%s"', [Name]);
end;

procedure TSheetSkill.DoTool(const Name: string; Input: TJson; var Answer: TAiToolAnswer);
var
  Sheet, Row, Column, Done, Count: Integer;
  Area: TCellArea;
  Text, Find, Before: string;
  First, Last: Integer;
begin
  if not FView.EndEdit(True) then
    raise EAiTool.Create('the user is typing a formula that cannot be read yet');
  if Name = 'read_range' then
  begin
    Sheet := SheetArg(Input);
    if TextArg(Input, 'range') = '' then
      Area := FView.Document[Sheet].UsedArea
    else
      Area := AreaArg(Input, Sheet);
    Answer.Output := Quoted('cells', CellsAsText(FView.Document, Sheet, Area,
      BoolArg(Input, 'formulas'), TextLimit));
    Answer.Summary := Format('셀 읽기: %s %s', [FView.Document[Sheet].State.Name,
      AreaName(Area)]);
  end
  else if Name = 'find_cells' then
  begin
    Find := Lower(NeedText(Input, 'text'));
    First := 0;
    Last := FView.Document.SheetCount - 1;
    if TextArg(Input, 'sheet') <> '' then
    begin
      First := SheetArg(Input);
      Last := First;
    end;
    Text := '';
    Count := 0;
    for Sheet := First to Last do
    begin
      Area := FView.Document[Sheet].UsedArea;
      for Row := 0 to Area.LastRow do
        for Column := 0 to Area.LastColumn do
        begin
          if FView.Document[Sheet].Find(Row, Column) = nil then
            Continue;
          Before := FView.Document.ShownText(Sheet, Row, Column);
          if (Pos(Find, Lower(Before)) = 0) and
            (Pos(Find, Lower(FView.Document.EditText(Sheet, Row, Column))) = 0) then
            Continue;
          Inc(Count);
          if Count <= 200 then
            Text := Text + SheetQualifier(FView.Document[Sheet].State.Name) +
              CellName(Row, Column) + #9 + ShortLine(Before) + #10;
        end;
    end;
    Answer.Output := Format('%d cells found; the first 200 are listed.'#10, [Count]) +
      Quoted('cells', TrimRight(Text));
    Answer.Summary := Format('셀 찾기: %d개', [Count]);
  end
  else if Name = 'apply_operations' then
  begin
    Before := FView.Document.StepMark;
    FView.Document.BeginGroup;
    try
      Answer := RunEdits(Input, 'operations', OpLimit, DoOp, Done);
    finally
      FView.Document.EndGroup;
    end;
    Answer.HasChanged := FView.Document.StepMark <> Before;
    if Answer.HasChanged then
      Stepped;
    Answer.Summary := Format('시트 편집 %d건', [Done]);
  end
  else
    raise EAiTool.CreateFmt('there is no tool "%s"', [Name]);
end;

end.
