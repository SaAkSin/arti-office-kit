{ Puts the changes of a sheet into its text. What is not changed keeps its bytes. }
unit Office.Sheet.Writer;

{$mode delphi}{$H+}

interface

uses
  Office.Sheet.Types, Office.Sheet.Model;

{ The text of the sheet with everything that was done to it. ArrayMark is the number that
  marks formulas which spill, or 0. }
function WriteSheet(const Xml: string; Sheet: TSheet; ArrayMark: Integer): string;
{ Whether any cell has to be written }
function HasCellChanges(Sheet: TSheet; out HasSpills: Boolean): Boolean;

implementation

uses
  SysUtils, Math, StrUtils, Office.Numbers, Office.Sheet.Refs, Office.Sheet.Xml,
  Office.Sheet.Structure, Office.Sheet.FutureFunctions;

const
  WrittenMarks = [cmContent, cmStyle, cmResult];

function HasCellChanges(Sheet: TSheet; out HasSpills: Boolean): Boolean;
var
  Row, At: Integer;
begin
  Result := False;
  HasSpills := False;
  for Row := 0 to Sheet.RowCount - 1 do
    for At := 0 to High(Sheet.State.Rows[Row].Cells) do
      with Sheet.State.Rows[Row].Cells[At] do
      begin
        if Marks * WrittenMarks <> [] then
          Result := True;
        if (cmContent in Marks) and (cmArray in Marks) then
          HasSpills := True;
      end;
end;

{ Rows and columns that stay in place }
function WithFreeze(const Xml: string; Rows, Columns: Integer): string;
var
  Reader: TTagReader;
  Tag, Pane, Part: string;
  Start, Stop, Inner, At: Integer;
begin
  Reader.Init(Xml);
  while Reader.Next do
  begin
    { A file without any view gets one, in front of these }
    if (Reader.Name = 'sheetFormatPr') or (Reader.Name = 'cols') or
      (Reader.Name = 'sheetData') then
    begin
      if (Rows = 0) and (Columns = 0) then
        Exit(Xml);
      Exit(WithFreeze(Splice(Xml, Reader.Start, Reader.Start, '<sheetViews>' +
        '<sheetView workbookViewId="0"/></sheetViews>'), Rows, Columns));
    end;
    if (Reader.Name <> 'sheetView') or (Reader.Kind = tkClose) then
      Continue;
    Start := Reader.Start;
    Inner := Reader.Finish;
    Tag := Copy(Xml, Start, Inner - Start);
    Stop := Inner;
    Pane := '';
    if (Rows > 0) or (Columns > 0) then
    begin
      Part := 'bottomRight';
      if Columns = 0 then
        Part := 'bottomLeft'
      else if Rows = 0 then
        Part := 'topRight';
      Pane := '<pane';
      if Columns > 0 then
        Pane := Pane + ' xSplit="' + IntToStr(Columns) + '"';
      if Rows > 0 then
        Pane := Pane + ' ySplit="' + IntToStr(Rows) + '"';
      Pane := Pane + ' topLeftCell="' + CellName(Rows, Columns) + '" activePane="' + Part +
        '" state="frozen"/><selection pane="' + Part + '"/>';
    end;
    if Reader.Kind = tkEmpty then
    begin
      if Pane <> '' then
        Tag := Copy(Tag, 1, Length(Tag) - 2) + '>' + Pane + '</sheetView>';
      Exit(Splice(Xml, Start, Stop, Tag));
    end;
    { The panes and selections come first }
    At := Inner;
    while Reader.Next and ((Reader.Name = 'pane') or (Reader.Name = 'selection')) do
    begin
      if Reader.Kind = tkOpen then
        Reader.Skip;
      At := Reader.Finish;
    end;
    Exit(Splice(Xml, Inner, At, Pane));
  end;
  Result := Xml;
end;

type
  TSheetWriter = class
  private
    FSheet: TSheet;
    FMark: Integer;
    FOut: TTextOut;
    FXml: string;
    { Up to here the text is written }
    FCopied: Integer;
    FLastRow, FLastColumn: Integer;
    function IsRewritten(Row, Column: Integer): Boolean;
    function CellXml(Row: Integer; const Cell: TSheetCell): string;
    function PatchedCell(Row: Integer; const Cell: TSheetCell; const Old: string): string;
    procedure CopyTo(Position: Integer);
    procedure WriteCells(Row, First, Last: Integer);
    procedure WriteRows(First, Last: Integer);
    procedure NoteCell(Row, Column: Integer);
    function RowHasChanges(Row: Integer): Boolean;
    procedure WriteRow(var Reader: TTagReader; Row: Integer);
    function WithDimension(const Text: string): string;
  public
    function Write(const Xml: string): string;
  end;

function ResultXml(const Value: TSheetValue; out Kind: string): string;
begin
  Kind := '';
  case Value.Kind of
    vkNumber:
      Result := '<v>' + DoubleToJsonText(Value.Num) + '</v>';
    vkLogical:
      begin
        Kind := 'b';
        Result := '<v>' + IntToStr(Ord(Value.Num <> 0)) + '</v>';
      end;
    vkError:
      begin
        Kind := 'e';
        Result := '<v>' + EscapeXml(Value.Text) + '</v>';
      end;
    vkText:
      begin
        Kind := 'str';
        Result := '<v>' + EscapeCellText(Value.Text) + '</v>';
      end;
  else
    Result := '';
  end;
end;

function TSheetWriter.IsRewritten(Row, Column: Integer): Boolean;
var
  Cell: PSheetCell;
begin
  Cell := FSheet.Find(Row, Column);
  Result := (Cell <> nil) and (cmContent in Cell.Marks);
end;

procedure TSheetWriter.CopyTo(Position: Integer);
begin
  if Position > FCopied then
    FOut.AddPart(FXml, FCopied, Position - FCopied);
  FCopied := Max(FCopied, Position);
end;

procedure TSheetWriter.NoteCell(Row, Column: Integer);
begin
  FLastRow := Max(FLastRow, Row);
  FLastColumn := Max(FLastColumn, Column);
end;

{ A whole cell. Nothing at all for an empty one without a style. }
function TSheetWriter.CellXml(Row: Integer; const Cell: TSheetCell): string;
var
  Head, Kind, Inner, Tail: string;
  At: Integer;
begin
  Head := '<c r="' + CellName(Row, Cell.Column) + '"';
  if Cell.Style <> 0 then
    Head := Head + ' s="' + IntToStr(Cell.Style) + '"';
  Tail := '';
  if Cell.Formula <> '' then
  begin
    Inner := '<f>';
    if cmArray in Cell.Marks then
    begin
      At := FSheet.ArrayAt(Row, Cell.Column);
      Inner := CellName(Row, Cell.Column);
      if At >= 0 then
      begin
        Inner := AreaName(FSheet.State.Arrays[At].Area);
        if FSheet.State.Arrays[At].Dynamic and (FMark > 0) then
          Tail := ' cm="' + IntToStr(FMark) + '"';
      end;
      Inner := '<f t="array" ref="' + Inner + '">';
    end;
    Inner := Inner + EscapeXml(FormulaToFile(Cell.Formula)) + '</f>' + ResultXml(Cell.Value,
      Kind);
  end
  else if Cell.Value.Kind = vkText then
  begin
    Kind := 'inlineStr';
    Inner := '<is><t xml:space="preserve">' + EscapeCellText(Cell.Value.Text) + '</t></is>';
  end
  else
    Inner := ResultXml(Cell.Value, Kind);
  if Inner = '' then
  begin
    if Cell.Style = 0 then
      Exit('');
    Exit(Head + '/>');
  end;
  if Kind <> '' then
    Head := Head + ' t="' + Kind + '"';
  Result := Head + Tail + '>' + Inner + '</c>';
end;

{ The cell of the file with another style, another result, or both }
function TSheetWriter.PatchedCell(Row: Integer; const Cell: TSheetCell; const Old: string):
  string;
var
  Reader: TTagReader;
  Tag, Inner, Kind, Value: string;
  Formula: TElement;
begin
  Reader.Init(Old);
  Reader.Next;
  Tag := Copy(Old, 1, Reader.Finish - 1);
  Inner := Copy(Old, Reader.Finish, MaxInt);
  if cmStyle in Cell.Marks then
  begin
    if Cell.Style = 0 then
      Tag := DropTagAttribute(Tag, 's')
    else if TagAttribute(Tag, 's') <> '' then
      Tag := SetTagAttribute(Tag, 's', IntToStr(Cell.Style))
    else
      Tag := StringReplace(Tag, ' r="' + CellName(Row, Cell.Column) + '"', ' r="' +
        CellName(Row, Cell.Column) + '" s="' + IntToStr(Cell.Style) + '"', []);
  end;
  if (cmResult in Cell.Marks) and FindElement(Old, 'f', 1, Formula) then
  begin
    Value := ResultXml(Cell.Value, Kind);
    Tag := DropTagAttribute(Tag, 't');
    if Kind <> '' then
      Tag := Copy(Tag, 1, Length(Tag) - 1) + ' t="' + Kind + '">';
    Inner := ElementText(Old, Formula) + Value + '</c>';
  end;
  Result := Tag + Inner;
end;

{ Cells First to Last of a row that the file does not have }
procedure TSheetWriter.WriteCells(Row, First, Last: Integer);
var
  At: Integer;
  Text: string;
begin
  for At := First to Last do
    if FSheet.State.Rows[Row].Cells[At].Marks * WrittenMarks <> [] then
    begin
      Text := CellXml(Row, FSheet.State.Rows[Row].Cells[At]);
      if Text = '' then
        Continue;
      FOut.Add(Text);
      NoteCell(Row, FSheet.State.Rows[Row].Cells[At].Column);
    end;
end;

function TSheetWriter.RowHasChanges(Row: Integer): Boolean;
var
  At: Integer;
begin
  Result := False;
  if Row < FSheet.RowCount then
    for At := 0 to High(FSheet.State.Rows[Row].Cells) do
      if FSheet.State.Rows[Row].Cells[At].Marks * WrittenMarks <> [] then
        Exit(True);
end;

{ Rows that the file does not have }
procedure TSheetWriter.WriteRows(First, Last: Integer);
var
  Row: Integer;
begin
  for Row := First to Min(Last, FSheet.RowCount - 1) do
  begin
    if not RowHasChanges(Row) then
      Continue;
    FOut.Add('<row r="' + IntToStr(Row + 1) + '">');
    WriteCells(Row, 0, High(FSheet.State.Rows[Row].Cells));
    FOut.Add('</row>');
  end;
end;

{ Reader is on the tag of the row }
procedure TSheetWriter.WriteRow(var Reader: TTagReader; Row: Integer);
var
  At, Column, CellRow, Start: Integer;
  Cells: TSheetCells;
  Text: string;
begin
  Cells := FSheet.State.Rows[Row].Cells;
  if Reader.Kind = tkEmpty then
  begin
    CopyTo(Reader.Finish - 2);
    FOut.Add('>');
    FCopied := Reader.Finish;
    WriteCells(Row, 0, High(Cells));
    FOut.Add('</row>');
    Exit;
  end;
  At := 0;
  while Reader.Next do
  begin
    if (Reader.Name = 'row') and (Reader.Kind = tkClose) then
    begin
      CopyTo(Reader.Start);
      WriteCells(Row, At, High(Cells));
      Exit;
    end;
    if (Reader.Name <> 'c') or (Reader.Kind = tkClose) then
    begin
      if Reader.Kind = tkOpen then
        Reader.Skip;
      Continue;
    end;
    Start := Reader.Start;
    if not ParseCell(Reader.Attribute('r'), CellRow, Column) then
      Column := MaxInt;
    if Reader.Kind = tkOpen then
      Reader.Skip;
    if (At <= High(Cells)) and (Cells[At].Column < Column) then
    begin
      CopyTo(Start);
      while (At <= High(Cells)) and (Cells[At].Column < Column) do
      begin
        WriteCells(Row, At, At);
        Inc(At);
      end;
    end;
    if (At > High(Cells)) or (Cells[At].Column <> Column) then
      Continue;
    if Cells[At].Marks * WrittenMarks <> [] then
    begin
      CopyTo(Start);
      Text := Copy(FXml, Start, Reader.Finish - Start);
      if cmContent in Cells[At].Marks then
        Text := CellXml(Row, Cells[At])
      else
        Text := PatchedCell(Row, Cells[At], Text);
      FOut.Add(Text);
      if Text <> '' then
        NoteCell(Row, Column);
      FCopied := Reader.Finish;
    end;
    Inc(At);
  end;
end;

{ The dimension only grows, because an old one that is too large does no harm }
function TSheetWriter.WithDimension(const Text: string): string;
const
  Behind: array[0..3] of string = ('sheetViews', 'sheetFormatPr', 'cols', 'sheetData');
var
  Element: TElement;
  Area, Old: TCellArea;
  I: Integer;
begin
  Result := Text;
  if FLastRow < 0 then
    Exit;
  Area := CellArea(0, 0, FLastRow, FLastColumn);
  if FindElement(Text, 'dimension', 1, Element) then
  begin
    if not ParseArea(TagAttribute(ElementTag(Text, Element), 'ref'), Old) or
      (Old.Contains(0, 0) and Old.Contains(FLastRow, FLastColumn)) then
      Exit;
    if (Old.LastRow >= FLastRow) and (Old.LastColumn >= FLastColumn) then
      Exit;
    Area := CellArea(Old.Row, Old.Column, Max(Old.LastRow, FLastRow), Max(Old.LastColumn,
      FLastColumn));
    Exit(Splice(Text, Element.Start, Element.Finish, '<dimension ref="' + AreaName(Area) +
      '"/>'));
  end;
  for I := 0 to High(Behind) do
    if FindElement(Text, Behind[I], 1, Element) then
      Exit(Splice(Text, Element.Start, Element.Start, '<dimension ref="' + AreaName(Area) +
        '"/>'));
end;

function TSheetWriter.Write(const Xml: string): string;
var
  Reader: TTagReader;
  NextRow, Row: Integer;
begin
  FXml := FreeSharedFormulas(Xml, IsRewritten);
  FOut.Init(Length(FXml) + 65536);
  FCopied := 1;
  FLastRow := -1;
  FLastColumn := -1;
  NextRow := 0;
  Reader.Init(FXml, Max(1, Pos('<sheetData', FXml)));
  while Reader.Next do
  begin
    if Reader.Name = 'sheetData' then
    begin
      if Reader.Kind = tkOpen then
        Continue;
      if Reader.Kind = tkEmpty then
      begin
        CopyTo(Reader.Finish - 2);
        FOut.Add('>');
        FCopied := Reader.Finish;
        WriteRows(0, MaxInt);
        FOut.Add('</sheetData>');
      end
      else
      begin
        CopyTo(Reader.Start);
        WriteRows(NextRow, MaxInt);
      end;
      Break;
    end;
    if (Reader.Name <> 'row') or (Reader.Kind = tkClose) then
      Continue;
    Row := Reader.Whole('r', NextRow + 1) - 1;
    if Row > NextRow then
    begin
      CopyTo(Reader.Start);
      WriteRows(NextRow, Row - 1);
    end;
    NextRow := Row + 1;
    if RowHasChanges(Row) then
      WriteRow(Reader, Row)
    else if Reader.Kind = tkOpen then
      Reader.Skip;
  end;
  CopyTo(Length(FXml) + 1);
  Result := WithDimension(FOut.Text);
end;

function WriteSheet(const Xml: string; Sheet: TSheet; ArrayMark: Integer): string;
var
  Writer: TSheetWriter;
  I: Integer;
  HasSpills: Boolean;
begin
  Result := WithoutMainPrefix(Xml);
  for I := 0 to High(Sheet.State.Changes) do
    with Sheet.State.Changes[I] do
      case Kind of
        scStructure: Result := ApplyStructure(Result, Name, Op);
        scOtherShift: Result := ShiftOtherSheet(Result, Name, Op.Shift);
        scRename: Result := RenameSheetInWorksheet(Result, Name, NewName);
        scFreeze: Result := WithFreeze(Result, Rows, Columns);
      end;
  if Sheet.State.Changes <> nil then
    Result := WithoutSingleMerges(Result);
  if not HasCellChanges(Sheet, HasSpills) then
    Exit;
  Writer := TSheetWriter.Create;
  try
    Writer.FSheet := Sheet;
    Writer.FMark := ArrayMark;
    Result := Writer.Write(WithAddresses(Result));
  finally
    Writer.Free;
  end;
end;

end.
