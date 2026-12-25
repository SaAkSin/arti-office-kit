{ The tests of the engine for spreadsheets. The golden cases hold what the original engine
  makes: see golden-sheet-format.mjs and golden-sheet.test.ts. Run with run.sh. }
program SheetTests;

{$mode delphi}{$H+}

uses
  {$ifdef unix}cwstring, {$endif}Classes, SysUtils, Office.Json, Office.Numbers,
  Office.ZipArchive, Office.Drawio.Xml, Office.Sheet.Types, Office.Sheet.NumberFormat,
  Office.Sheet.Refs, Office.Sheet.Formula, Office.Sheet.Evaluate, Office.Sheet.Functions,
  Office.Sheet.AreaFunctions, Office.Sheet.LookupFunctions, Office.Sheet.MoneyFunctions,
  Office.Sheet.Xml, Office.Sheet.Structure, Office.Sheet.Styles, Office.Sheet.Model,
  Office.Sheet.Package, Office.Sheet.Document;

var
  Checks, Failures: Integer;

procedure Check(const What, Wanted, Got: string);
var
  At: Integer;
begin
  Inc(Checks);
  if Wanted = Got then
    Exit;
  Inc(Failures);
  if Failures > 25 then
    Exit;
  At := 1;
  while (At <= Length(Wanted)) and (At <= Length(Got)) and (Wanted[At] = Got[At]) do
    Inc(At);
  WriteLn('FAILED ', What, ' at ', At);
  WriteLn('  wanted ', QuoteJson(Copy(Wanted, At - 60, 160)));
  WriteLn('  got    ', QuoteJson(Copy(Got, At - 60, 160)));
  Flush(Output);
end;

procedure Expect(const What: string; Value: Boolean);
begin
  Check(What, 'True', BoolToStr(Value, True));
end;

procedure TestFormats(const FileName: string);
var
  Lines: TStringList;
  Item, Given: TJson;
  Value: TSheetValue;
  I: Integer;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(FileName);
    for I := 0 to Lines.Count - 1 do
    begin
      Item := TJson.Parse(Lines[I]);
      try
        Given := Item.Find('value');
        if IsText(Given) then
          Value := TextValue(Given.AsString)
        else
          Value := NumberValue(Given.AsNumber);
        Check('format ' + TextOf(Item.Find('pattern')) + ' of ' + Given.ToText,
          TextOf(Item.Find('text')), FormatSheetValue(Value, TextOf(Item.Find('pattern'))).Text);
      finally
        Item.Free;
      end;
    end;
  finally
    Lines.Free;
  end;
  Check('one more place', '#,##0.0;-#,##0.0', WithDecimals('#,##0;-#,##0', 1));
  Check('one place less', '0', WithDecimals('0.0', -1));
  Check('places of percent', '0.00%', WithDecimals('0.0%', 1));
end;

{ Formulas }

type
  { One sheet with some values }
  TValueSource = class(TFormulaSource)
    Cells: array[0..30, 0..15] of TSheetValue;
    function SheetNumber(const Name: string): Integer; override;
    function SheetTitle(Sheet: Integer): string; override;
    function CellValue(Sheet, Row, Column: Integer): TSheetValue; override;
    function CellFormula(Sheet, Row, Column: Integer): string; override;
    function UsedArea(Sheet: Integer): TCellArea; override;
    function RowIsHidden(Sheet, Row: Integer): Boolean; override;
    function NameFormula(const Name: string; Sheet: Integer): TFormulaNode; override;
    function TableArea(const Text: string; Sheet, Row, Column: Integer; out AreaSheet: Integer;
      out Area: TCellArea): Boolean; override;
  end;

function TValueSource.SheetNumber(const Name: string): Integer;
begin
  Result := Ord(SameText(Name, 'Data')) - 1;
end;

function TValueSource.SheetTitle(Sheet: Integer): string;
begin
  Result := 'Data';
end;

function TValueSource.CellValue(Sheet, Row, Column: Integer): TSheetValue;
begin
  if (Row > High(Cells)) or (Column > High(Cells[0])) then
    Exit(EmptyValue);
  Result := Cells[Row, Column];
end;

function TValueSource.CellFormula(Sheet, Row, Column: Integer): string;
begin
  Result := '';
end;

function TValueSource.UsedArea(Sheet: Integer): TCellArea;
begin
  Result := CellArea(0, 0, High(Cells), High(Cells[0]));
end;

function TValueSource.RowIsHidden(Sheet, Row: Integer): Boolean;
begin
  Result := False;
end;

function TValueSource.NameFormula(const Name: string; Sheet: Integer): TFormulaNode;
begin
  Result := nil;
end;

function TValueSource.TableArea(const Text: string; Sheet, Row, Column: Integer;
  out AreaSheet: Integer; out Area: TCellArea): Boolean;
begin
  Result := False;
end;

function ValueOfJson(Item: TJson): TSheetValue;
begin
  case Item.Kind of
    jkString: Result := TextValue(Item.AsString);
    jkBoolean: Result := LogicalValue(Item.AsBoolean);
    jkObject: Result := ErrorValue(TextOf(Item.Find('error')));
  else
    Result := NumberValue(Item.AsNumber);
  end;
end;

function Describe(const Value: TSheetValue): string;
begin
  case Value.Kind of
    vkEmpty: Result := 'nothing';
    vkText: Result := '"' + Value.Text + '"';
    vkError: Result := Value.Text;
    vkLogical: Result := BoolToStr(Value.Num <> 0, True);
  else
    Result := FloatToStrF(Value.Num, ffGeneral, 12, 0);
  end;
end;

function ValueOfFormula(Source: TFormulaSource; const Formula: string; AsArray: Boolean):
  string;
var
  Node: TFormulaNode;
  Value: TSheetValue;
begin
  try
    Node := ParseFormula(Formula);
    try
      Value := SingleValue(Source, EvaluateFormula(Source, Node, 0, 0, 8, AsArray), 0, 8);
      { A formula that finds an empty cell shows 0 }
      if Value.Kind = vkEmpty then
        Value := NumberValue(0);
      Result := Describe(Value);
    finally
      Node.Free;
    end;
  except
    on E: Exception do
      Result := E.ClassName + ' ' + E.Message;
  end;
end;

procedure TestFormulas(const FileName: string);
var
  Lines: TStringList;
  Item: TJson;
  Source: TValueSource;
  I, Row, Column: Integer;
begin
  Lines := TStringList.Create;
  Source := TValueSource.Create;
  try
    Lines.LoadFromFile(FileName);
    Item := TJson.Parse(Lines[0]);
    try
      for I := 0 to Item.Count - 1 do
      begin
        ParseCell(Item.Keys[I], Row, Column);
        Source.Cells[Row, Column] := ValueOfJson(Item[I]);
      end;
    finally
      Item.Free;
    end;
    for I := 1 to Lines.Count - 1 do
    begin
      Item := TJson.Parse(Lines[I]);
      try
        Check('formula ' + TextOf(Item.Find('formula')), Describe(ValueOfJson(
          Item.Find('value'))), ValueOfFormula(Source, TextOf(Item.Find('formula')), True));
      finally
        Item.Free;
      end;
    end;
    Check('a cell of an area', '800.5', ValueOfFormula(Source, 'SUM(B3:B3)', False));
    { Without an array formula, one cell of the area beside the formula counts }
    Check('own row', '#VALUE!', ValueOfFormula(Source, 'B2:B4*2', False));
    Check('own row in the area', Describe(TextValue('price!')), ValueOfFormula(Source,
      'B1:B4&"!"', False));
  finally
    Source.Free;
    Lines.Free;
  end;
end;

{ What the original engine makes of parts and files }

function NumberIn(Item: TJson; const Key: string; Default: Double = 0): Double;
begin
  Result := Default;
  if IsNumber(Item.Find(Key)) then
    Result := Item.Find(Key).AsNumber;
end;

function WholeIn(Item: TJson; const Key: string): Integer;
begin
  Result := Round(NumberIn(Item, Key));
end;

function OpOfJson(Item: TJson): TStructureOp;
var
  Kind: string;
  Axis: TSheetAxis;
  Area: TJson;
begin
  Kind := TextOf(Item.Find('kind'));
  Axis := saRow;
  if Pos('col', Kind) > 0 then
    Axis := saColumn;
  if Pos('merge', Kind) > 0 then
  begin
    Area := Item.Find('range');
    Result := MergeOp(CellArea(WholeIn(Area, 'startRow'), WholeIn(Area, 'startColumn'),
      WholeIn(Area, 'endRow'), WholeIn(Area, 'endColumn')), Kind = 'merge-cells');
  end
  else if Pos('size', Kind) > 0 then
    Result := SizeOp(Axis, WholeIn(Item, 'start'), WholeIn(Item, 'end'), NumberIn(Item,
      'size', -1))
  else if Pos('hidden', Kind) > 0 then
    Result := HiddenOp(Axis, WholeIn(Item, 'start'), WholeIn(Item, 'end'),
      Item.Find('hidden').AsBoolean)
  else if Pos('insert', Kind) > 0 then
    Result := ShiftOp(Axis, WholeIn(Item, 'index'), WholeIn(Item, 'count'))
  else
    Result := ShiftOp(Axis, WholeIn(Item, 'index'), -WholeIn(Item, 'count'));
end;

function RunPart(const How, Xml: string; Op: TJson): string;
var
  Added: TAddedTableColumns;
begin
  if How = 'addresses' then
    Exit(WithAddresses(Xml));
  if How = 'sheet' then
    Exit(ApplyStructure(Xml, 'First', OpOfJson(Op)));
  if How = 'other' then
    Exit(ShiftOtherSheet(Xml, 'Data', OpOfJson(Op).Shift));
  if How = 'names' then
    Exit(ShiftFormulaElements(Xml, 'definedName', 'Data', OpOfJson(Op).Shift));
  if How = 'chart' then
    Exit(ShiftFormulaElements(Xml, 'c:f', 'Data', OpOfJson(Op).Shift));
  if How = 'drawing' then
    Exit(ShiftAnchors(Xml, OpOfJson(Op).Shift));
  Result := ShiftTable(Xml, OpOfJson(Op).Shift, Added);
end;

function ColorOfJson(Value: TJson): TSheetColor;
begin
  if IsText(Value) then
    Result := RgbColor(StrToInt('$' + Copy(Value.AsString, 2, 6)))
  else if IsRecord(Value) then
    Result := ThemeSheetColor(WholeIn(Value, 'theme'), NumberIn(Value, 'tint'))
  else
    Result := NoSheetColor;
end;

function ChangeOfJson(Edit: TJson): TStyleChange;
const
  Edges: array[seLeft..seBottom] of string = ('borderLeft', 'borderRight', 'borderTop',
    'borderBottom');
var
  I: Integer;
  Edge: TSheetEdge;
  Key: string;
  Value: TJson;
begin
  Result.Clear;
  for I := 0 to Edit.Count - 1 do
  begin
    Key := Edit.Keys[I];
    Value := Edit[I];
    if Key = 'bold' then
    begin
      Include(Result.Fields, sfBold);
      Result.Bold := Value.AsBoolean;
    end
    else if Key = 'italic' then
    begin
      Include(Result.Fields, sfItalic);
      Result.Italic := Value.AsBoolean;
    end
    else if Key = 'underline' then
    begin
      Include(Result.Fields, sfUnderline);
      Result.Underline := Value.AsBoolean;
    end
    else if Key = 'underlineStyle' then
    begin
      Include(Result.Fields, sfDoubleUnderline);
      Result.DoubleUnderline := True;
    end
    else if Key = 'strikethrough' then
    begin
      Include(Result.Fields, sfStrike);
      Result.Strike := Value.AsBoolean;
    end
    else if Key = 'fontFamily' then
    begin
      Include(Result.Fields, sfFontName);
      Result.FontName := Value.AsString;
    end
    else if Key = 'fontSize' then
    begin
      Include(Result.Fields, sfFontSize);
      Result.FontSize := Value.AsNumber;
    end
    else if Key = 'fontColor' then
    begin
      Include(Result.Fields, sfFontColor);
      Result.FontColor := ColorOfJson(Value);
    end
    else if Key = 'fillColor' then
    begin
      Include(Result.Fields, sfFill);
      Result.Fill := ColorOfJson(Value);
    end
    else if Key = 'numberFormat' then
    begin
      Include(Result.Fields, sfNumberFormat);
      Result.NumberFormat := Value.AsString;
    end
    else if Key = 'horizontalAlignment' then
    begin
      Include(Result.Fields, sfHorizontal);
      Result.Horizontal := Value.AsString;
    end
    else if Key = 'verticalAlignment' then
    begin
      Include(Result.Fields, sfVertical);
      Result.Vertical := Value.AsString;
    end
    else if Key = 'wrapText' then
    begin
      Include(Result.Fields, sfWrap);
      Result.Wrap := Value.AsBoolean;
    end
    else if Key = 'textRotation' then
    begin
      Include(Result.Fields, sfRotation);
      Result.Rotation := Round(Value.AsNumber);
    end
    else if Key = 'indent' then
    begin
      Include(Result.Fields, sfIndent);
      Result.Indent := Round(Value.AsNumber);
    end
    else
      for Edge := seLeft to seBottom do
        if Key = Edges[Edge] then
        begin
          Include(Result.Fields, TStyleField(Ord(sfLeft) + Ord(Edge)));
          Result.Lines[Edge] := SheetLine(TextOf(Member(Value, 'style')),
            ColorOfJson(Member(Value, 'color')));
        end;
  end;
end;

{ What stands behind a formula depends on who works it out }
function WithoutResults(const Xml: string): string;
var
  At, Start: Integer;
  Reader: TTagReader;
  Cell: string;
  Element, Value: TElement;
begin
  Result := Xml;
  if FindElement(Xml, 'dimension', 1, Element) then
    Result := Splice(Xml, Element.Start, Element.Finish, '');
  At := 1;
  while FindElement(Result, 'c', At, Element) do
  begin
    Start := Element.Start;
    At := Element.Finish;
    Cell := ElementText(Result, Element);
    if Pos('<f', Cell) = 0 then
      Continue;
    if FindElement(Cell, 'v', 1, Value) then
      Cell := Splice(Cell, Value.Start, Value.Finish, '');
    Reader.Init(Cell);
    Reader.Next;
    Cell := DropTagAttribute(Copy(Cell, 1, Reader.Finish - 1), 't') + Copy(Cell,
      Reader.Finish, MaxInt);
    Result := Splice(Result, Start, At, Cell);
    At := Start + Length(Cell);
  end;
  { Rows with nothing in them }
  At := 1;
  while FindElement(Result, 'row', At, Element) do
  begin
    Start := Element.Start;
    At := Element.Finish;
    if ElementInner(Result, Element) <> '' then
      Continue;
    Cell := ElementTag(Result, Element);
    if not Element.Empty then
      Cell := Copy(Cell, 1, Length(Cell) - 1) + '/>';
    if Cell = '<row r="' + TagAttribute(Cell, 'r') + '"/>' then
      Cell := '';
    Result := Splice(Result, Start, At, Cell);
    At := Start + Length(Cell);
  end;
end;

function PartOf(const Bytes: TBytes; const Name: string): string;
var
  Archive: TZipArchive;
  Data: TBytes;
begin
  Archive := TZipArchive.Create(Bytes);
  try
    Result := '';
    if Archive.Read(Name, Data) then
      Result := TextOfBytes(Data);
  finally
    Archive.Free;
  end;
end;

procedure RunFile(const What: string; const Bytes: TBytes; Item: TJson);
var
  Doc: TSheetDocument;
  Step, Value, Parts: TJson;
  Op: TStructureOp;
  I, Row, Column: Integer;
  Saved: TBytes;
  Areas: TCellAreas;
begin
  Doc := TSheetDocument.CreateFrom(Bytes);
  try
    for I := 0 to Item.Find('ops').Count - 1 do
    begin
      Op := OpOfJson(Item.Find('ops')[I]);
      if Op.Kind = stShift then
        Doc.InsertLines(0, Op.Shift.Axis, Op.Shift.Index, Op.Shift.Count)
      else
        Doc.SetSize(0, Op.Axis, Op.First, Op.Last, Op.Size);
    end;
    for I := 0 to Item.Find('steps').Count - 1 do
    begin
      Step := Item.Find('steps')[I];
      Row := Round(Step[0].AsNumber);
      Column := Round(Step[1].AsNumber);
      Value := Step[2];
      SetLength(Areas, 1);
      Areas[0] := CellArea(Row, Column, Row, Column);
      if (Step.Count > 3) and IsRecord(Step[3]) then
        Doc.SetStyle(0, Areas, ChangeOfJson(Step[3]))
      else if IsText(Value) then
        Doc.SetText(0, Row, Column, Value.AsString)
      else if IsNumber(Value) then
        Doc.SetText(0, Row, Column, StringReplace(DoubleToJsonText(Value.AsNumber), '1e+21',
          '1000000000000000000000', []))
      else if Value.Kind = jkBoolean then
        Doc.SetText(0, Row, Column, 'TRUE')
      else
        Doc.ClearContents(0, Areas);
    end;
    Saved := Doc.Save(EncodeDate(2026, 12, 24));
    Parts := Item.Find('parts');
    for I := 0 to Parts.Count - 1 do
      Check(What + ' ' + Parts.Keys[I], Parts[I].AsString, StringReplace(WithoutResults(
        PartOf(Saved, Parts.Keys[I])), '<calcPr fullCalcOnLoad="1"/>', '', []));
  finally
    Doc.Free;
  end;
end;

procedure TestParts(const FileName: string);
var
  Lines: TStringList;
  Texts, Item, Edits: TJson;
  Kind, From, Got: string;
  Styles: TStylesheet;
  Bytes: TBytes;
  I, J: Integer;
begin
  Lines := TStringList.Create;
  Lines.LoadFromFile(FileName);
  Texts := TJson.Parse(Lines[0]);
  try
    for I := 1 to Lines.Count - 1 do
    begin
      Item := TJson.Parse(Lines[I]);
      try
        Kind := TextOf(Item.Find('kind'));
        From := TextOf(Item.Find('from'));
        if Kind = 'part' then
        begin
          Got := '';
          { Where the original refuses to delete, this one writes #REF! as Excel does }
          if Item.Find('error') <> nil then
            Continue;
          try
            Got := RunPart(TextOf(Item.Find('how')), TextOf(Texts.Find('from').Find(From)),
              Item.Find('op'));
          except
            on E: Exception do
              Got := E.ClassName + ' ' + E.Message;
          end;
          Check('line ' + IntToStr(I + 1) + ' ' + TextOf(Item.Find('how')), TextOf(
            Item.Find('result')), Got);
        end
        else if Kind = 'styles' then
        begin
          Styles := TStylesheet.Create(TextOf(Texts.Find('from').Find(From)), '');
          try
            Edits := Item.Find('edits');
            for J := 0 to Edits.Count - 1 do
              Check('style ' + Edits[J].ToText, IntToStr(WholeIn(Edits[J], 'index')),
                IntToStr(Styles.Resolve(WholeIn(Edits[J], 'base'), ChangeOfJson(
                Edits[J].Find('edit')))));
            Check('stylesheet', TextOf(Item.Find('result')), Styles.Serialize);
          finally
            Styles.Free;
          end;
        end
        else
        begin
          DecodeBase64(TextOf(Texts.Find('files').Find(From)), Bytes);
          RunFile('file ' + IntToStr(I + 1), Bytes, Item);
        end;
      finally
        Item.Free;
      end;
    end;
  finally
    Texts.Free;
    Lines.Free;
  end;
end;

{ Editing }

function Areas(const Text: string): TCellAreas;
begin
  Result := ParseAreas(Text);
end;

function Area(const Text: string): TCellArea;
begin
  ParseArea(Text, Result);
end;

procedure Enter(Doc: TSheetDocument; const Place, Text: string; Sheet: Integer = 0);
var
  Row, Column: Integer;
begin
  ParseCell(Place, Row, Column);
  Doc.SetText(Sheet, Row, Column, Text);
end;

function Shown(Doc: TSheetDocument; const Place: string; Sheet: Integer = 0): string;
begin
  { The cells of an area with commas, and its rows with slashes }
  Result := StringReplace(StringReplace(Doc.AreaText(Sheet, Area(Place)), #9, ',',
    [rfReplaceAll]), #10, '/', [rfReplaceAll]);
end;

function InCell(Doc: TSheetDocument; const Place: string; Sheet: Integer = 0): string;
var
  Row, Column: Integer;
begin
  ParseCell(Place, Row, Column);
  Result := Doc.EditText(Sheet, Row, Column);
end;

function LookText(const Look: TCellLook): string;
var
  Edge: TSheetEdge;
begin
  Result := Format('%s %g %d%d%d%d%d%d %d %x %x %s %s %s %d %d', [Look.FontName, Look.FontSize,
    Ord(Look.Bold), Ord(Look.Italic), Ord(Look.Underline), Ord(Look.DoubleUnderline),
    Ord(Look.Strike), Ord(Look.Wrap), Look.Raised, Look.FontColor.Rgb + Look.FontColor.Theme,
    Look.Fill.Rgb + Look.Fill.Theme, Look.NumberFormat, Look.Horizontal, Look.Vertical,
    Look.Rotation, Look.Indent]);
  for Edge := seLeft to seBottom do
    Result := Result + ' ' + Look.Lines[Edge].Style;
end;

{ Everything that can be seen of a workbook }
function Seen(Doc: TSheetDocument): string;
var
  I, Row, At: Integer;
  Sheet: TSheet;
begin
  Result := '';
  for I := 0 to Doc.SheetCount - 1 do
  begin
    Sheet := Doc[I];
    Result := Result + '# ' + Sheet.State.Name + ' ' + BoolToStr(Sheet.State.Hidden, True) +
      Format(' %d %d', [Sheet.State.FrozenRows, Sheet.State.FrozenColumns]) + #10;
    for Row := 0 to Sheet.RowCount - 1 do
    begin
      if Sheet.RowIsHidden(Row) or (Sheet.RowHeight(Row) >= 0) then
        Result := Result + Format('row %d %g %s'#10, [Row + 1, Sheet.RowHeight(Row), BoolToStr(
          Sheet.RowIsHidden(Row), True)]);
      for At := 0 to High(Sheet.State.Rows[Row].Cells) do
        with Sheet.State.Rows[Row].Cells[At] do
          if (Value.Kind <> vkEmpty) or (Formula <> '') or (Style <> 0) then
            Result := Result + CellName(Row, Column) + ' ' + Describe(Value) + ' =' + Formula +
              ' ' + LookText(Doc.Styles.Look(Style)) + #10;
    end;
    for At := 0 to 40 do
      Result := Result + Format('%g%s ', [Sheet.ColumnWidth(At), BoolToStr(
        Sheet.ColumnIsHidden(At), True)]);
    for At := 0 to High(Sheet.State.Merges) do
      Result := Result + AreaName(Sheet.State.Merges[At]) + ' ';
    Result := Result + #10;
  end;
end;

function Reopened(Doc: TSheetDocument): TSheetDocument;
begin
  Result := TSheetDocument.CreateFrom(Doc.Save(EncodeDate(2026, 12, 24)));
end;

{ What was refused, or an empty text }
type
  TAttempt = procedure(Doc: TSheetDocument);

function Refusal(Doc: TSheetDocument; Attempt: TAttempt): string;
var
  Before: string;
begin
  Result := '';
  Before := Seen(Doc);
  try
    Attempt(Doc);
  except
    on E: ESheetEdit do
      Result := E.Message;
  end;
  Check('nothing changed', Before, Seen(Doc));
end;

procedure TryHalfArray(Doc: TSheetDocument);
begin
  Enter(Doc, 'A1', '=SUM(');
end;

procedure TryNoSheet(Doc: TSheetDocument);
begin
  Doc.DeleteSheet(0);
end;

procedure TryBadName(Doc: TSheetDocument);
begin
  Doc.RenameSheet(0, 'a/b');
end;

procedure TestEditing;
var
  Doc, Again: TSheetDocument;
  Sheet, Row, Column, I: Integer;
  Where: TCellArea;
  Change: TStyleChange;
  Start: string;
  Bytes: TBytes;
begin
  Doc := TSheetDocument.Create;
  try
    Expect('new is not modified', not Doc.Modified);
    Start := Seen(Doc);
    Enter(Doc, 'A1', '1');
    Enter(Doc, 'A2', '2.5');
    Enter(Doc, 'A3', '=sum(a1:a2)');
    Check('sum', '3.5', Shown(Doc, 'A3'));
    Check('capitals', '=SUM(A1:A2)', InCell(Doc, 'A3'));
    Enter(Doc, 'A1', '10');
    Check('recalculated', '12.5', Shown(Doc, 'A3'));
    Enter(Doc, 'B1', '50%');
    Check('percent', '50%', Shown(Doc, 'B1'));
    Check('percent in the cell', '50%', InCell(Doc, 'B1'));
    Enter(Doc, 'B2', '2026-12-24');
    Check('date', '2026-12-24', Shown(Doc, 'B2'));
    Enter(Doc, 'B3', '''007');
    Check('text', '007', Shown(Doc, 'B3'));
    Check('text in the cell', '''007', InCell(Doc, 'B3'));
    Enter(Doc, 'B4', 'true');
    Check('logical', 'TRUE', Shown(Doc, 'B4'));
    Expect('refuses a broken formula', Refusal(Doc, TryHalfArray) <> '');
    Expect('refuses to delete the last sheet', Refusal(Doc, TryNoSheet) <> '');
    Expect('refuses a name', Refusal(Doc, TryBadName) <> '');
    Again := Reopened(Doc);
    try
      Check('reopened', Seen(Doc), Seen(Again));
    finally
      Again.Free;
    end;
    I := 0;
    while Doc.CanUndo do
    begin
      Doc.Undo(Sheet, Where);
      Inc(I);
    end;
    Check('steps', '8', IntToStr(I));
    Check('undone', Start, Seen(Doc));
    Expect('undone is not modified', not Doc.Modified);
    while Doc.CanRedo do
      Doc.Redo(Sheet, Where);
    Check('redone', '12.5', Shown(Doc, 'A3'));

    { Filling }
    Enter(Doc, 'D1', '1');
    Enter(Doc, 'D2', '3');
    Doc.Fill(0, Area('D1:D2'), Area('D1:D6'));
    Check('series', '1/3/5/7/9/11', Shown(Doc, 'D1:D6'));
    Enter(Doc, 'E1', '월요일');
    Doc.Fill(0, Area('E1'), Area('E1:H1'));
    Check('days', '월요일,화요일,수요일,목요일', Shown(Doc, 'E1:H1'));
    Enter(Doc, 'E2', '11월');
    Doc.Fill(0, Area('E2'), Area('E2:H2'));
    Check('months', '11월,12월,1월,2월', Shown(Doc, 'E2:H2'));
    Enter(Doc, 'E3', '제3장');
    Enter(Doc, 'E4', 'Item 9');
    Doc.Fill(0, Area('E3:E4'), Area('E3:F4'));
    Check('numbered', '제3장,제3장/Item 9,Item 10', Shown(Doc, 'E3:F4'));
    Enter(Doc, 'E5', '=D5*$A$1');
    Doc.Fill(0, Area('E5'), Area('E5:E6'));
    Check('formula', '=D6*$A$1', InCell(Doc, 'E6'));
    Doc.Fill(0, Area('D3:D4'), Area('D1:D4'));
    Check('upwards', '1/3/5/7', Shown(Doc, 'D1:D4'));

    { Rows }
    Doc.InsertLines(0, saRow, 1, 2);
    Check('moved', '=SUM(A1:A4)', InCell(Doc, 'A5'));
    Enter(Doc, 'A2', '100');
    Check('counted', '112.5', Shown(Doc, 'A5'));
    Doc.DeleteLines(0, saRow, 1, 2);
    Check('back', '=SUM(A1:A2)', InCell(Doc, 'A3'));
    Check('counted again', '12.5', Shown(Doc, 'A3'));
    Doc.DeleteLines(0, saRow, 0, 2);
    Check('nothing left', '=SUM(#REF!)', InCell(Doc, 'A1'));
    Check('error', '#REF!', Shown(Doc, 'A1'));
    Doc.Undo(Sheet, Where);
    Check('undone deletion', '12.5', Shown(Doc, 'A3'));

    { Copying }
    Doc.PasteBlock(0, Area('J3'), Doc.CopyBlock(0, Area('A3')), pkAll);
    Check('copied formula', '=SUM(J1:J2)', InCell(Doc, 'J3'));
    Doc.PasteBlock(0, Area('K3:K6'), Doc.CopyBlock(0, Area('A1:A2')), pkValues);
    Check('copied values', '10/2.5/10/2.5', Shown(Doc, 'K3:K6'));
    Where := Doc.PasteText(0, 9, 0, 'a'#9'"b'#10'c"'#9'3'#10'=1+1'#9#9'x'#10);
    Check('pasted area', 'A10:C11', AreaName(Where));
    Check('pasted', '3', Shown(Doc, 'C10'));
    Check('pasted formula', '2', Shown(Doc, 'A11'));

    { Looks }
    Change.Clear;
    Change.Fields := [sfBold, sfFill];
    Change.Bold := True;
    Change.Fill := RgbColor($FFFF00);
    Doc.SetStyle(0, Areas('A1:B2'), Change);
    Expect('bold', Doc.CellLook(0, 1, 1).Bold);
    Doc.SetBorders(0, Areas('A1:C3'), bkOutline, SheetLine('thin', RgbColor(0)));
    Check('left line', 'thin', Doc.CellLook(0, 1, 0).Lines[seLeft].Style);
    Check('no inner line', '', Doc.CellLook(0, 1, 0).Lines[seRight].Style);
    Check('right line', 'thin', Doc.CellLook(0, 1, 2).Lines[seRight].Style);
    Doc.SetBorders(0, Areas('A1:C3'), bkRight, SheetLine('thick', RgbColor(0)));
    Check('one side', 'thick', Doc.CellLook(0, 0, 2).Lines[seRight].Style);
    Check('only there', '', Doc.CellLook(0, 0, 1).Lines[seRight].Style);
    Doc.ChangeDecimals(0, Areas('A3'), 1);
    Check('more places', '12.50', Shown(Doc, 'A3'));
    Doc.ChangeDecimals(0, Areas('A3'), -1);
    Doc.ChangeDecimals(0, Areas('A3'), -1);
    Check('fewer places', '13', Shown(Doc, 'A3'));
    Doc.MergeCells(0, Area('A1:B2'), True);
    Check('merge', 'center bottom', Doc.CellLook(0, 0, 0).Horizontal + ' ' +
      Doc.CellLook(0, 0, 0).Vertical);
    Check('merged', '10,/,', Shown(Doc, 'A1:B2'));
    Enter(Doc, 'B2', '4');
    Check('goes into the first cell', '4', Shown(Doc, 'A1'));
    Doc.MergeCells(0, Area('B2:C3'), False);
    Check('one merge', '1', IntToStr(Length(Doc[0].State.Merges)));
    Doc.UnmergeCells(0, Area('A1:C3'));
    Check('no merge', '0', IntToStr(Length(Doc[0].State.Merges)));
    Doc.SetSize(0, saRow, 2, 4, 30);
    Doc.SetSize(0, saColumn, 1, 1, 20);
    Doc.SetHidden(0, saColumn, 3, 4, True);
    Doc.SetHidden(0, saRow, 5, 5, True);
    Doc.Freeze(0, 1, 2);
    Again := Reopened(Doc);
    try
      Check('reopened with looks', Seen(Doc), Seen(Again));
    finally
      Again.Free;
    end;
  finally
    Doc.Free;
  end;

  { Sheets, spilled arrays, sorting and finding }
  Doc := TSheetDocument.Create;
  try
    for I := 1 to 5 do
    begin
      Enter(Doc, 'A' + IntToStr(I), IntToStr((I * 3) mod 5));
      Enter(Doc, 'B' + IntToStr(I), 'r' + IntToStr(I));
    end;
    Doc.SortRows(0, Area('A1:B5'), 0, False, False);
    Check('sorted', '0,r5/1,r2/2,r4/3,r1/4,r3', Shown(Doc, 'A1:B5'));
    Doc.SortRows(0, Area('A1:B5'), 1, True, True);
    Check('sorted with a heading', '0,r5/2,r4/4,r3/1,r2/3,r1', Shown(Doc, 'A1:B5'));
    Enter(Doc, 'D1', '=SORT(A1:A5)');
    Check('spilled', '0/1/2/3/4', Shown(Doc, 'D1:D5'));
    Enter(Doc, 'A1', '9');
    Check('spilled again', '1/2/3/4/9', Shown(Doc, 'D1:D5'));
    Enter(Doc, 'F1', '=F2+1');
    Enter(Doc, 'F2', '=F1+1');
    Enter(Doc, 'F3', '=F1+7');
    Check('waits for itself', '0/0/7', Shown(Doc, 'F1:F3'));
    Enter(Doc, 'F2', '1');
    Check('waits no longer', '2/1/9', Shown(Doc, 'F1:F3'));
    Enter(Doc, 'D3', 'x');
    Check('no room', '#SPILL!//x//', Shown(Doc, 'D1:D5'));
    Doc.ClearContents(0, Areas('D3'));
    Check('room again', '1/2/3/4/9', Shown(Doc, 'D1:D5'));
    Again := Reopened(Doc);
    try
      Check('reopened with an array', Seen(Doc), Seen(Again));
      Enter(Again, 'A1', '0');
      Check('spills after opening', '0/1/2/3/4', Shown(Again, 'D1:D5'));
    finally
      Again.Free;
    end;
    Doc.Undo(Sheet, Where);
    Check('undone room', '#SPILL!//x//', Shown(Doc, 'D1:D5'));
    Doc.ClearContents(0, Areas('D1:D3'));
    Check('gone', '////', Shown(Doc, 'D1:D5'));
    Doc.Undo(Sheet, Where);
    Doc.Undo(Sheet, Where);
    Check('undone array', '1/2/3/4/9', Shown(Doc, 'D1:D5'));
    Check('new sheet', '1', IntToStr(Doc.AddSheet));
    Enter(Doc, 'A1', '=Sheet1!A2*2', 1);
    Doc.RenameSheet(0, '내 시트');
    Check('renamed', '=''내 시트''!A2*2', InCell(Doc, 'A1', 1));
    Expect('refuses to delete a used sheet', Refusal(Doc, TryNoSheet) <> '');
    Doc.InsertLines(0, saRow, 0, 1);
    Check('other sheet follows', '=''내 시트''!A3*2', InCell(Doc, 'A1', 1));
    Doc.MoveSheet(1, 0);
    Check('order', 'Sheet2', Doc[0].State.Name);
    Doc.HideSheet(0, True);
    Again := Reopened(Doc);
    try
      Check('reopened with sheets', Seen(Doc), Seen(Again));
    finally
      Again.Free;
    end;
    Doc.HideSheet(0, False);
    Doc.DeleteSheet(0);
    Check('one sheet', '1', IntToStr(Doc.SheetCount));
    Row := 0;
    Column := 0;
    Expect('found', Doc.FindText(0, 'R3', False, Row, Column));
    Check('found at', 'B4', CellName(Row, Column));
    Expect('found once', Doc.FindText(0, 'r3', False, Row, Column));
    Check('found the same', 'B4', CellName(Row, Column));
    Expect('not found', not Doc.FindText(0, 'zzz', True, Row, Column));
    Check('replaced', '5', IntToStr(Doc.ReplaceText(0, Areas('B1:B10'), 'r', 'Q-')));
    Check('replaced text', 'Q-3', Shown(Doc, 'B4'));
    Bytes := Doc.Save(EncodeDate(2026, 12, 24));
    Doc.MarkSaved;
    Expect('saved', not Doc.Modified);
    Doc.Undo(Sheet, Where);
    Expect('modified by undo', Doc.Modified);
    Doc.Redo(Sheet, Where);
    Expect('saved by redo', not Doc.Modified);
  finally
    Doc.Free;
  end;
end;

{ Edits in any order. What was saved has to open as what was seen, and undo has to bring
  back every step. }
procedure TestAnyOrder(const FileName: string);
const
  Entries: array[0..11] of string = ('5', '-2.25', 'word', '=A1+B2', '=SUM(A1:C9)', '=Data!A3*2',
    '=SEQUENCE(2,2)', '2026-01-31', '12%', 'TRUE', '=IF(C3>1,"y",D4)', '=First!B2&"!"');
var
  Lines: TStringList;
  Texts: TJson;
  Doc, Again: TSheetDocument;
  Bytes: TBytes;
  Round, Step, Sheet, Row, Column, I: Integer;
  Names, States: array of string;
  Where: TCellArea;
  Change: TStyleChange;
  What, Last: string;

  procedure Note(const State: string);
  begin
    if State <> States[High(States)] then
    begin
      SetLength(States, Length(States) + 1);
      States[High(States)] := State;
    end;
  end;

  procedure OneEdit;
  begin
    Sheet := Random(Doc.SheetCount);
    Row := Random(14);
    Column := Random(9);
    Where := CellArea(Row, Column, Row + Random(4), Column + Random(3));
    What := IntToStr(Random(20));
    case StrToInt(What) of
      0..4: Doc.SetText(Sheet, Row, Column, Entries[Random(Length(Entries))]);
      5: Doc.ClearContents(Sheet, Areas(AreaName(Where)));
      6:
        begin
          Change.Clear;
          Change.Fields := [sfItalic, sfNumberFormat];
          Change.Italic := Random(2) = 0;
          Change.NumberFormat := '0.0';
          Doc.SetStyle(Sheet, Areas(AreaName(Where)), Change);
        end;
      7: Doc.SetBorders(Sheet, Areas(AreaName(Where)), TBorderKind(Random(8)), SheetLine(
          'thin', RgbColor(255)));
      8, 9: Doc.InsertLines(Sheet, TSheetAxis(Random(2)), Random(12), 1 + Random(3));
      10, 11: Doc.DeleteLines(Sheet, TSheetAxis(Random(2)), Random(12), 1 + Random(2));
      12: Doc.MergeCells(Sheet, Where, Random(2) = 0);
      13: Doc.UnmergeCells(Sheet, Where);
      14: Doc.PasteBlock(Random(Doc.SheetCount), CellArea(Random(9), Random(9), 20, 20),
          Doc.CopyBlock(Sheet, Where), TPasteKind(Random(3)));
      15: Doc.Fill(Sheet, Where, CellArea(Where.Row, Where.Column, Where.LastRow + 3,
          Where.LastColumn));
      16: Doc.SortRows(Sheet, CellArea(0, 0, 12, 8), Random(5), Random(2) = 0, False);
      17: Doc.SetSize(Sheet, TSheetAxis(Random(2)), Row, Row + 2, 18 + Random(20));
      18: Doc.SetHidden(Sheet, TSheetAxis(Random(2)), Row, Row + 1, Random(2) = 0);
      19:
        case Random(5) of
          0: Doc.AddSheet;
          1: Doc.RenameSheet(Sheet, 'S ' + IntToStr(Step));
          2: Doc.MoveSheet(Sheet, Random(Doc.SheetCount));
          3: Doc.DeleteSheet(Sheet);
          4: Doc.Freeze(Sheet, Random(3), Random(3));
        end;
    end;
  end;

begin
  Lines := TStringList.Create;
  Lines.LoadFromFile(FileName);
  Texts := TJson.Parse(Lines[0]);
  Lines.Free;
  RandSeed := 20261224;
  Names := ['RICH', 'PLAIN', 'FULL'];
  try
    for Round := 0 to 59 do
    begin
      DecodeBase64(TextOf(Texts.Find('files').Find(Names[Round mod 3])), Bytes);
      Doc := TSheetDocument.CreateFrom(Bytes);
      try
        Expect('unchanged bytes ' + Names[Round mod 3], TextOfBytes(Bytes) = TextOfBytes(Doc.Save(Now)));
        { The results in these files are not all true }
        Doc.Book.CalculateAll;
        States := [Seen(Doc)];
        for Step := 1 to 25 do
        begin
          try
            OneEdit;
          except
            { Refused, which leaves everything as it was }
            on E: ESheetEdit do
              Check(Format('round %d refused %s: %s', [Round, What, E.Message]), States[High(
                States)], Seen(Doc));
          end;
          Note(Seen(Doc));
        end;
        Again := Reopened(Doc);
        try
          Check('round ' + IntToStr(Round) + ' reopened', Seen(Doc), Seen(Again));
        finally
          Again.Free;
        end;
        Last := Seen(Doc);
        I := High(States);
        while Doc.CanUndo do
        begin
          Doc.Undo(Sheet, Where);
          What := Seen(Doc);
          if What = States[I] then
            Continue;
          Dec(I);
          if I < 0 then
            Break;
          Check(Format('round %d undone to %d', [Round, I]), States[I], What);
        end;
        Check('all undone', '0', IntToStr(I));
        Expect('all undone is not modified', not Doc.Modified);
        while Doc.CanRedo do
          Doc.Redo(Sheet, Where);
        Check('round ' + IntToStr(Round) + ' redone', Last, Seen(Doc));
      finally
        Doc.Free;
      end;
    end;
  finally
    Texts.Free;
  end;
end;

begin
  { As the app does, for systems that are not set to UTF-8 }
  SetMultiByteConversionCodePage(CP_UTF8);
  TestFormats(ParamStr(1));
  TestFormulas(ParamStr(3));
  TestParts(ParamStr(2));
  TestEditing;
  TestAnyOrder(ParamStr(2));
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
