{ One sheet in memory: its cells, rows and columns, and reading them from the file.

  The arrays of a sheet can be shared with older states that undo keeps. So a row makes its
  cells its own before it changes them. }
unit Office.Sheet.Model;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Sheet.Types, Office.Sheet.Refs, Office.Sheet.Structure;

type
  ESheetRead = class(Exception);

  TCellMark = (
    { The cell is written anew: its value or formula was edited }
    cmContent,
    { Only the style was edited }
    cmStyle,
    { A formula has another result than in the file }
    cmResult,
    { The value belongs to the formula of another cell }
    cmSpilled,
    { There is no result in the file, or it is asked for again }
    cmStale,
    { This program does not know the formula, and keeps the result of the file }
    cmUnknown,
    { The formula works with whole areas }
    cmArray,
    { The formula needs its own result }
    cmCircular);
  TCellMarks = set of TCellMark;

  TSheetCell = record
    Column, Style: Integer;
    Value: TSheetValue;
    { As people see it, without the = }
    Formula: string;
    Marks: TCellMarks;
  end;
  PSheetCell = ^TSheetCell;
  TSheetCells = array of TSheetCell;

  TSheetRow = record
    { In the order of the columns }
    Cells: TSheetCells;
    { In points, or below 0 for the usual height }
    Height: Double;
    Hidden: Boolean;
    Style: Integer;
    { The height that large letters ask for. 0 means that nobody has looked. }
    Fitted: Double;
  end;

  TSheetColumn = record
    { In letters, or below 0 for the usual width }
    Width: Double;
    Hidden: Boolean;
    Style: Integer;
    { Columns that the file describes together have the same number. 0 is for the ones that
      it does not describe. New columns between them belong to them too. }
    Group: Integer;
  end;

  { An array formula, and the cells that it fills }
  TSheetArray = record
    Area: TCellArea;
    { Its size follows the result }
    Dynamic: Boolean;
  end;

  { What has to be done with the text of a sheet, in this order }
  TSheetChangeKind = (scStructure, scOtherShift, scRename, scFreeze);
  TSheetChange = record
    Kind: TSheetChangeKind;
    { The name that formulas knew the moving sheet by, or the old name }
    Name, NewName: string;
    Op: TStructureOp;
    Rows, Columns: Integer;
  end;

  { Everything that undo has to keep }
  TSheetState = record
    Name, Part: string;
    IsWorksheet, Hidden, VeryHidden: Boolean;
    Rows: array of TSheetRow;
    Columns: array of TSheetColumn;
    Merges: TCellAreas;
    Arrays: array of TSheetArray;
    { Rows and columns that stay in place }
    FrozenRows, FrozenColumns: Integer;
    { The last number of a group of columns }
    LastGroup: Integer;
    ShowGrid, ShowZeros: Boolean;
    { In points and letters }
    DefaultHeight, DefaultWidth: Double;
    TabColor: string;
    { The columns that were ever used }
    Width: Integer;
    Changes: array of TSheetChange;
  end;

  TSharedTexts = array of string;

  TSheet = class
  private
    function GetRowCount: Integer;
    procedure NeedRow(Row: Integer);
    procedure ReadColumns(const Xml: string);
    procedure ReadCells(const Xml: string; const Texts: TSharedTexts);
    procedure ReadSettings(const Xml: string);
    procedure ShiftRows(const Shift: TLineShift);
    procedure ShiftColumns(const Shift: TLineShift);
    procedure SplitGroups(First, Last: Integer; Fills: Boolean);
  public
    State: TSheetState;
    constructor Create;
    procedure ReadXml(const Xml: string; const Texts: TSharedTexts);
    { The place of the cell in its row, or -1 }
    function IndexOf(Row, Column: Integer): Integer;
    { nil when there is no such cell. The pointer holds until the next change. }
    function Find(Row, Column: Integer): PSheetCell;
    { The cell, or an empty one with the style that belongs there }
    function CellAt(Row, Column: Integer): TSheetCell;
    function StyleAt(Row, Column: Integer): Integer;
    { Puts the cell in, or replaces the one that is there }
    procedure Put(Row: Integer; const Cell: TSheetCell);
    procedure Drop(Row, Column: Integer);
    { The cell for a change of its result alone }
    function Edit(Row, Column: Integer): PSheetCell;
    { Moves cells, sizes, merged areas and arrays. Formulas are not touched. }
    procedure ShiftLines(const Shift: TLineShift);
    procedure SetRowHeight(First, Last: Integer; Height: Double);
    procedure SetColumnWidth(First, Last: Integer; Width: Double);
    procedure HideLines(Axis: TSheetAxis; First, Last: Integer; Hidden: Boolean);
    { Points, or below 0 for the usual height }
    function RowHeight(Row: Integer): Double;
    { Letters }
    function ColumnWidth(Column: Integer): Double;
    function RowIsHidden(Row: Integer): Boolean;
    function ColumnIsHidden(Column: Integer): Boolean;
    { From A1 to the last cell }
    function UsedArea: TCellArea;
    { The merged area that this cell belongs to }
    function MergeAt(Row, Column: Integer; out Area: TCellArea): Boolean;
    { The array formula that fills this cell, or -1 }
    function ArrayAt(Row, Column: Integer): Integer;
    { The area with every merged area that it touches }
    function WholeMerges(const Area: TCellArea): TCellArea;
    { The last row that holds a cell or a setting, and one more }
    property RowCount: Integer read GetRowCount;
  end;

function EmptyCell(Column, Style: Integer): TSheetCell;
{ Nothing that would have to be written }
function IsBare(const Cell: TSheetCell): Boolean;
{ The texts that cells share, without the marks of single letters }
function ReadSharedTexts(const Xml: string): TSharedTexts;

implementation

uses
  Math, DateUtils, Office.Sheet.Xml, Office.Sheet.FutureFunctions;

function EmptyCell(Column, Style: Integer): TSheetCell;
begin
  Result.Column := Column;
  Result.Style := Style;
  Result.Value := EmptyValue;
  Result.Formula := '';
  Result.Marks := [];
end;

function IsBare(const Cell: TSheetCell): Boolean;
begin
  Result := (Cell.Marks = []) and (Cell.Style = 0) and (Cell.Formula = '') and
    (Cell.Value.Kind = vkEmpty);
end;

{ The texts in <t>, without those that only tell how to read others }
function ReadRichText(var Reader: TTagReader; const Closing: string): string;
begin
  Result := '';
  while Reader.Next do
  begin
    if (Reader.Kind = tkClose) and (Reader.Name = Closing) then
      Exit;
    if Reader.Kind <> tkOpen then
      Continue;
    if (Reader.Name = 'rPh') then
      Reader.Skip
    else if Reader.Name = 't' then
      Result := Result + DecodeCellText(Reader.Text);
  end;
end;

function ReadSharedTexts(const Xml: string): TSharedTexts;
var
  Reader: TTagReader;
  Count: Integer;
begin
  Result := nil;
  Count := 0;
  Reader.Init(Xml);
  while Reader.Next do
  begin
    if (Reader.Name <> 'si') or (Reader.Kind = tkClose) then
      Continue;
    if Count = Length(Result) then
      SetLength(Result, Count * 2 + 64);
    if Reader.Kind = tkOpen then
      Result[Count] := ReadRichText(Reader, 'si');
    Inc(Count);
  end;
  SetLength(Result, Count);
end;

{ TSheet }

constructor TSheet.Create;
begin
  inherited;
  State.IsWorksheet := True;
  State.ShowGrid := True;
  State.ShowZeros := True;
  State.DefaultHeight := 15;
  State.DefaultWidth := 8.43;
end;

function TSheet.GetRowCount: Integer;
begin
  Result := Length(State.Rows);
end;

procedure TSheet.NeedRow(Row: Integer);
var
  Old, I: Integer;
begin
  Old := Length(State.Rows);
  if Row < Old then
    Exit;
  SetLength(State.Rows, Row + 1);
  for I := Old to Row do
    State.Rows[I].Height := -1;
end;

procedure TSheet.ReadSettings(const Xml: string);
var
  Reader: TTagReader;
  Pixels: Double;
  Area: TCellArea;
begin
  Reader.Init(Xml);
  while Reader.Next do
  begin
    if Reader.Kind = tkClose then
      Continue;
    if Reader.Name = 'sheetData' then
    begin
      { The merged areas come behind the cells }
      if Reader.Kind = tkEmpty then
        Continue;
      Reader.Init(Xml, Max(1, LastPos('</sheetData>', Xml)));
      if not Reader.Next then
        Exit;
    end
    else if Reader.Name = 'sheetView' then
    begin
      State.ShowGrid := Reader.Flag('showGridLines', True);
      State.ShowZeros := Reader.Flag('showZeros', True);
    end
    else if Reader.Name = 'pane' then
    begin
      if (Reader.Attribute('state') = 'frozen') or
        (Reader.Attribute('state') = 'frozenSplit') then
      begin
        State.FrozenRows := EnsureRange(Trunc(Reader.Number('ySplit', 0)), 0, 1000);
        State.FrozenColumns := EnsureRange(Trunc(Reader.Number('xSplit', 0)), 0, 200);
      end;
    end
    else if Reader.Name = 'sheetFormatPr' then
    begin
      State.DefaultHeight := Reader.Number('defaultRowHeight', 15);
      if State.DefaultHeight <= 0 then
        State.DefaultHeight := 15;
      Pixels := Reader.Number('baseColWidth', 8);
      { The base counts letters. Five pixels are added at the sides, and the whole is a
        multiple of eight. }
      Pixels := Ceil((Pixels * 7 + 5) / 8) * 8;
      State.DefaultWidth := Reader.Number('defaultColWidth', Pixels / 7);
    end
    else if Reader.Name = 'tabColor' then
      State.TabColor := Copy(Xml, Reader.Start, Reader.Finish - Reader.Start)
    else if Reader.Name = 'mergeCell' then
      if ParseArea(Reader.Attribute('ref'), Area) and not Area.IsCell then
      begin
        SetLength(State.Merges, Length(State.Merges) + 1);
        State.Merges[High(State.Merges)] := Area;
      end;
  end;
end;

procedure TSheet.ReadColumns(const Xml: string);
var
  Reader: TTagReader;
  Element: TElement;
  First, Last, I, Old: Integer;
  Column: TSheetColumn;
begin
  if not FindElement(Xml, 'cols', 1, Element) then
    Exit;
  Reader.Init(ElementText(Xml, Element));
  while Reader.Next do
  begin
    if (Reader.Name <> 'col') or (Reader.Kind = tkClose) then
      Continue;
    First := EnsureRange(Reader.Whole('min', 1), 1, MaxSheetColumns) - 1;
    Last := EnsureRange(Reader.Whole('max', First + 1), 1, MaxSheetColumns) - 1;
    Column.Width := Reader.Number('width', -1);
    Column.Hidden := Reader.Flag('hidden', False);
    Column.Style := Reader.Whole('style', 0);
    Inc(State.LastGroup);
    Column.Group := State.LastGroup;
    Old := Length(State.Columns);
    if Last >= Old then
    begin
      SetLength(State.Columns, Last + 1);
      for I := Old to Last do
        State.Columns[I].Width := -1;
    end;
    for I := First to Last do
      State.Columns[I] := Column;
  end;
end;

{ 2024-03-01T10:00:00 as a number }
function SerialOfIso(const Text: string): Double;
var
  Year, Month, Day, Hour, Minute, Second: Integer;
begin
  Year := StrToIntDef(Copy(Text, 1, 4), 1900);
  Month := StrToIntDef(Copy(Text, 6, 2), 1);
  Day := StrToIntDef(Copy(Text, 9, 2), 1);
  Hour := StrToIntDef(Copy(Text, 12, 2), 0);
  Minute := StrToIntDef(Copy(Text, 15, 2), 0);
  Second := StrToIntDef(Copy(Text, 18, 2), 0);
  Result := SerialOfDate(Year, Month, Day) + (Hour * 3600 + Minute * 60 + Second) / 86400;
end;

type
  TSharedFormula = record
    Text: string;
    Row, Column: Integer;
  end;

procedure TSheet.ReadCells(const Xml: string; const Texts: TSharedTexts);
var
  Reader: TTagReader;
  Shared: array of TSharedFormula;
  Row, NextRow, NextColumn, Column, CellRow, Index, Code: Integer;
  Cell: TSheetCell;
  Kind, Address, Raw: string;
  HasValue, Ordered: Boolean;
  Number: Double;
  Item: TSheetArray;
  Area: TCellArea;
  Cells: TSheetCells;
  Count: Integer;

  procedure Finish;
  begin
    if Row < 0 then
      Exit;
    SetLength(Cells, Count);
    State.Rows[Row].Cells := Cells;
    Cells := nil;
    Count := 0;
  end;

  procedure ReadFormula;
  var
    Text: string;
    Id: Integer;
  begin
    Kind := Reader.Attribute('t');
    Id := Reader.Whole('si', -1);
    Address := Reader.Attribute('ref');
    Text := '';
    if Reader.Kind = tkOpen then
      Text := FormulaFromFile(Reader.Text);
    if Kind = 'dataTable' then
    begin
      Include(Cell.Marks, cmUnknown);
      Cell.Formula := 'TABLE()';
      Exit;
    end;
    if (Kind = 'shared') and (Id >= 0) and (Id < 1000000) then
    begin
      if Text <> '' then
      begin
        if Id > High(Shared) then
          SetLength(Shared, Id + 16);
        Shared[Id].Text := Text;
        Shared[Id].Row := Row;
        Shared[Id].Column := Cell.Column;
      end
      else if (Id <= High(Shared)) and (Shared[Id].Text <> '') then
        Text := MoveFormula(Shared[Id].Text, Row - Shared[Id].Row, Cell.Column -
          Shared[Id].Column);
    end
    else if Kind = 'array' then
    begin
      Include(Cell.Marks, cmArray);
      if ParseArea(Address, Item.Area) and (Item.Area.Row = Row) and
        (Item.Area.Column = Cell.Column) then
      begin
        SetLength(State.Arrays, Length(State.Arrays) + 1);
        State.Arrays[High(State.Arrays)] := Item;
      end;
    end;
    Cell.Formula := Text;
  end;

begin
  Shared := nil;
  Cells := nil;
  Count := 0;
  Row := -1;
  NextRow := 0;
  NextColumn := 0;
  Reader.Init(Xml, Max(1, Pos('<sheetData', Xml)));
  while Reader.Next do
  begin
    if Reader.Name = 'sheetData' then
    begin
      if Reader.Kind <> tkOpen then
        Break;
    end
    else if (Reader.Name = 'row') and (Reader.Kind <> tkClose) then
    begin
      Finish;
      Row := Reader.Whole('r', NextRow + 1) - 1;
      if (Row < 0) or (Row >= MaxSheetRows) then
        raise ESheetRead.Create('시트의 행 번호를 읽을 수 없습니다.');
      NextRow := Row + 1;
      NextColumn := 0;
      NeedRow(Row);
      Cells := State.Rows[Row].Cells;
      Count := Length(Cells);
      State.Rows[Row].Height := Reader.Number('ht', -1);
      State.Rows[Row].Hidden := Reader.Flag('hidden', False);
      if Reader.Flag('customFormat', False) then
        State.Rows[Row].Style := Reader.Whole('s', 0);
    end
    else if (Reader.Name = 'c') and (Reader.Kind <> tkClose) and (Row >= 0) then
    begin
      Address := Reader.Attribute('r');
      Column := NextColumn;
      if (Address <> '') and (not ParseCell(Address, CellRow, Column) or (CellRow <> Row)) then
        raise ESheetRead.Create('셀 주소 ' + Address + '을(를) 읽을 수 없습니다.');
      NextColumn := Column + 1;
      if Column >= MaxSheetColumns then
        Continue;
      Cell := EmptyCell(Column, Reader.Whole('s', 0));
      Item.Dynamic := Reader.Attribute('cm') <> '';
      Address := Reader.Attribute('t');
      HasValue := False;
      if Reader.Kind = tkOpen then
        while Reader.Next do
        begin
          if Reader.Kind = tkClose then
          begin
            if Reader.Name = 'c' then
              Break;
            Continue;
          end;
          if Reader.Name = 'f' then
          begin
            Raw := Address;
            ReadFormula;
            Address := Raw;
          end
          else if (Reader.Name = 'v') and (Reader.Kind = tkOpen) then
          begin
            HasValue := True;
            Raw := Reader.Text;
            if Address = 's' then
            begin
              Index := StrToIntDef(Raw, -1);
              if (Index >= 0) and (Index <= High(Texts)) then
                Cell.Value := TextValue(Texts[Index])
              else
                Cell.Value := TextValue('');
            end
            else if Address = 'str' then
              Cell.Value := TextValue(DecodeCellText(Raw))
            else if Address = 'b' then
              Cell.Value := LogicalValue(Trim(Raw) = '1')
            else if Address = 'e' then
              Cell.Value := ErrorValue(Raw)
            else if Address = 'd' then
              Cell.Value := NumberValue(SerialOfIso(Raw))
            else
            begin
              Val(Trim(Raw), Number, Code);
              if Code = 0 then
                Cell.Value := NumberValue(Number)
              else
                HasValue := Trim(Raw) <> '';
            end;
          end
          else if (Reader.Name = 'is') and (Reader.Kind = tkOpen) then
          begin
            HasValue := True;
            Cell.Value := TextValue(ReadRichText(Reader, 'is'));
          end;
        end;
      if (Cell.Formula <> '') and not HasValue then
        Include(Cell.Marks, cmStale);
      if Cell.Column >= State.Width then
        State.Width := Cell.Column + 1;
      Ordered := (Count = 0) or (Cells[Count - 1].Column < Column);
      if not Ordered then
      begin
        { Not in the order of the columns, which Excel does not write }
        SetLength(Cells, Count);
        State.Rows[Row].Cells := Cells;
        Put(Row, Cell);
        Cells := State.Rows[Row].Cells;
        Count := Length(Cells);
        Continue;
      end;
      if Count = Length(Cells) then
        SetLength(Cells, Count * 2 + 4);
      Cells[Count] := Cell;
      Inc(Count);
    end;
  end;
  Finish;
  { The other cells of an array only show what its formula gives }
  for Index := 0 to High(State.Arrays) do
  begin
    Area := State.Arrays[Index].Area;
    if Area.IsCell then
      Continue;
    for CellRow := Area.Row to Min(Area.LastRow, RowCount - 1) do
      for Column := 0 to High(State.Rows[CellRow].Cells) do
        with State.Rows[CellRow].Cells[Column] do
          if Area.Contains(CellRow, Column) and (Formula = '') then
            Include(Marks, cmSpilled);
  end;
end;

procedure TSheet.ReadXml(const Xml: string; const Texts: TSharedTexts);
begin
  ReadSettings(Xml);
  ReadColumns(Xml);
  ReadCells(Xml, Texts);
end;

{ The place of a column in a row, or where it would be put }
function PlaceIn(const Cells: TSheetCells; Column: Integer; out At: Integer): Boolean;
var
  Low, High, Middle: Integer;
begin
  Low := 0;
  High := Length(Cells) - 1;
  { Most rows are filled from the left without gaps }
  if (Column <= High) and (Cells[Column].Column = Column) then
  begin
    At := Column;
    Exit(True);
  end;
  while Low <= High do
  begin
    Middle := (Low + High) div 2;
    if Cells[Middle].Column = Column then
    begin
      At := Middle;
      Exit(True);
    end;
    if Cells[Middle].Column < Column then
      Low := Middle + 1
    else
      High := Middle - 1;
  end;
  At := Low;
  Result := False;
end;

function TSheet.IndexOf(Row, Column: Integer): Integer;
begin
  if (Row < 0) or (Row >= Length(State.Rows)) or
    not PlaceIn(State.Rows[Row].Cells, Column, Result) then
    Result := -1;
end;

function TSheet.Find(Row, Column: Integer): PSheetCell;
var
  At: Integer;
begin
  At := IndexOf(Row, Column);
  if At < 0 then
    Exit(nil);
  Result := @State.Rows[Row].Cells[At];
end;

function TSheet.StyleAt(Row, Column: Integer): Integer;
var
  Cell: PSheetCell;
begin
  Cell := Find(Row, Column);
  if Cell <> nil then
    Exit(Cell.Style);
  Result := 0;
  if Row < Length(State.Rows) then
    Result := State.Rows[Row].Style;
  if (Result = 0) and (Column < Length(State.Columns)) then
    Result := State.Columns[Column].Style;
end;

function TSheet.CellAt(Row, Column: Integer): TSheetCell;
var
  Cell: PSheetCell;
begin
  Cell := Find(Row, Column);
  if Cell <> nil then
    Result := Cell^
  else
    Result := EmptyCell(Column, StyleAt(Row, Column));
end;

procedure TSheet.Put(Row: Integer; const Cell: TSheetCell);
var
  At: Integer;
  Known: Boolean;
begin
  NeedRow(Row);
  if Cell.Column >= State.Width then
    State.Width := Cell.Column + 1;
  with State.Rows[Row] do
  begin
    Fitted := 0;
    Known := PlaceIn(Cells, Cell.Column, At);
    { SetLength makes the array the own one of this row }
    if Known then
      SetLength(Cells, Length(Cells))
    else
      Insert(Cell, Cells, At);
    Cells[At] := Cell;
  end;
end;

procedure TSheet.Drop(Row, Column: Integer);
var
  At: Integer;
begin
  At := IndexOf(Row, Column);
  if At < 0 then
    Exit;
  with State.Rows[Row] do
  begin
    Fitted := 0;
    SetLength(Cells, Length(Cells));
    Delete(Cells, At, 1);
  end;
end;

function TSheet.Edit(Row, Column: Integer): PSheetCell;
var
  At: Integer;
begin
  At := IndexOf(Row, Column);
  if At < 0 then
    Exit(nil);
  SetLength(State.Rows[Row].Cells, Length(State.Rows[Row].Cells));
  Result := @State.Rows[Row].Cells[At];
end;

{ Rows and columns }

procedure TSheet.ShiftRows(const Shift: TLineShift);
var
  Old, I, Count: Integer;
  Above, Row: Integer;
  Cells: TSheetCells;
begin
  Old := Length(State.Rows);
  if Shift.Index >= Old then
    Exit;
  if Shift.Count < 0 then
  begin
    Delete(State.Rows, Shift.Index, Min(-Shift.Count, Old - Shift.Index));
    Exit;
  end;
  if Old + Shift.Count > MaxSheetRows then
    Count := MaxSheetRows
  else
    Count := Old + Shift.Count;
  SetLength(State.Rows, Count);
  for I := Count - 1 downto Shift.Index + Shift.Count do
    State.Rows[I] := State.Rows[I - Shift.Count];
  { New rows look like the one above }
  Above := Shift.Index - 1;
  Cells := nil;
  if Above >= 0 then
    for I := 0 to High(State.Rows[Above].Cells) do
      if State.Rows[Above].Cells[I].Style <> 0 then
      begin
        SetLength(Cells, Length(Cells) + 1);
        Cells[High(Cells)] := EmptyCell(State.Rows[Above].Cells[I].Column,
          State.Rows[Above].Cells[I].Style);
        Cells[High(Cells)].Marks := [cmStyle];
      end;
  for Row := Shift.Index to Min(Count, Shift.Index + Shift.Count) - 1 do
  begin
    State.Rows[Row] := Default(TSheetRow);
    State.Rows[Row].Height := -1;
    State.Rows[Row].Cells := Cells;
  end;
end;

procedure TSheet.ShiftColumns(const Shift: TLineShift);
var
  Row, I, Old, Kept, Left, Style: Integer;
  Cells: TSheetCells;
  New: TSheetCell;
  Next: TSheetColumn;
begin
  for Row := 0 to High(State.Rows) do
  begin
    if State.Rows[Row].Cells = nil then
      Continue;
    if State.Rows[Row].Cells[High(State.Rows[Row].Cells)].Column < Shift.Index then
    begin
      { New columns at the right end of a row take the look of the last cell only when
        that cell is right beside them }
      if (Shift.Count < 0) or
        (State.Rows[Row].Cells[High(State.Rows[Row].Cells)].Column <> Shift.Index - 1) then
        Continue;
    end;
    Cells := Copy(State.Rows[Row].Cells);
    Kept := 0;
    Style := 0;
    for I := 0 to High(Cells) do
    begin
      if Cells[I].Column = Shift.Index - 1 then
        Style := Cells[I].Style;
      Left := Cells[I].Column;
      if MovePosition(Left, Shift) and (Left < MaxSheetColumns) then
      begin
        Cells[Kept] := Cells[I];
        Cells[Kept].Column := Left;
        Inc(Kept);
      end;
    end;
    SetLength(Cells, Kept);
    State.Rows[Row].Cells := Cells;
    if (Shift.Count > 0) and (Style <> 0) then
      for I := Shift.Index to Min(MaxSheetColumns, Shift.Index + Shift.Count) - 1 do
      begin
        New := EmptyCell(I, Style);
        New.Marks := [cmStyle];
        Put(Row, New);
      end;
  end;
  State.Width := 0;
  for Row := 0 to High(State.Rows) do
    if State.Rows[Row].Cells <> nil then
      State.Width := Max(State.Width, State.Rows[Row].Cells[High(
        State.Rows[Row].Cells)].Column + 1);
  Old := Length(State.Columns);
  if Shift.Index >= Old then
    Exit;
  if Shift.Count < 0 then
  begin
    Delete(State.Columns, Shift.Index, Min(-Shift.Count, Old - Shift.Index));
    Exit;
  end;
  Next := State.Columns[Shift.Index];
  SetLength(State.Columns, Min(MaxSheetColumns, Old + Shift.Count));
  for I := High(State.Columns) downto Shift.Index + Shift.Count do
    State.Columns[I] := State.Columns[I - Shift.Count];
  for I := Shift.Index to Min(High(State.Columns), Shift.Index + Shift.Count - 1) do
  begin
    State.Columns[I] := Default(TSheetColumn);
    State.Columns[I].Width := -1;
    if (Shift.Index > 0) and (Next.Group > 0) and
      (State.Columns[Shift.Index - 1].Group = Next.Group) then
      State.Columns[I] := Next;
  end;
end;

procedure TSheet.ShiftLines(const Shift: TLineShift);
var
  I, Kept: Integer;
  Area: TCellArea;
  Areas: TCellAreas;
  Arrays: array of TSheetArray;
begin
  if Shift.Axis = saRow then
    ShiftRows(Shift)
  else
    ShiftColumns(Shift);
  Areas := nil;
  for I := 0 to High(State.Merges) do
  begin
    Area := State.Merges[I];
    if not MoveArea(Area, Shift) or Area.IsCell then
      Continue;
    SetLength(Areas, Length(Areas) + 1);
    Areas[High(Areas)] := Area;
  end;
  State.Merges := Areas;
  SetLength(Arrays, Length(State.Arrays));
  Kept := 0;
  for I := 0 to High(State.Arrays) do
  begin
    Arrays[Kept] := State.Arrays[I];
    if MoveArea(Arrays[Kept].Area, Shift) then
      Inc(Kept);
  end;
  SetLength(Arrays, Kept);
  SetLength(State.Arrays, 0);
  SetLength(State.Arrays, Kept);
  for I := 0 to Kept - 1 do
    State.Arrays[I] := Arrays[I];
end;

procedure TSheet.SetRowHeight(First, Last: Integer; Height: Double);
var
  I: Integer;
begin
  NeedRow(Last);
  for I := First to Last do
    State.Rows[I].Height := Height;
end;

{ The file describes these columns on their own from now on. Fills: also the ones that it did
  not describe. }
procedure TSheet.SplitGroups(First, Last: Integer; Fills: Boolean);
var
  I, Before, Old: Integer;
begin
  Before := -1;
  for I := First to High(State.Columns) do
  begin
    Old := State.Columns[I].Group;
    if (I > Last) and (Old <> Before) then
      Break;
    if (I = First) or (I = Last + 1) or (Old <> Before) then
      Inc(State.LastGroup);
    Before := Old;
    if (Old > 0) or Fills and (I <= Last) then
      State.Columns[I].Group := State.LastGroup;
  end;
end;

procedure TSheet.SetColumnWidth(First, Last: Integer; Width: Double);
var
  I, Old: Integer;
begin
  Old := Length(State.Columns);
  SetLength(State.Columns, Max(Old, Last + 1));
  for I := Old to High(State.Columns) do
    State.Columns[I].Width := -1;
  for I := First to Last do
    State.Columns[I].Width := Width;
  if Last >= First then
    SplitGroups(First, Last, Width >= 0);
end;

procedure TSheet.HideLines(Axis: TSheetAxis; First, Last: Integer; Hidden: Boolean);
var
  I: Integer;
begin
  if Axis = saRow then
  begin
    NeedRow(Last);
    for I := First to Last do
      State.Rows[I].Hidden := Hidden;
    Exit;
  end;
  if Last > High(State.Columns) then
    SetColumnWidth(Last + 1, Last, -1);
  { Makes the array the own one }
  SetLength(State.Columns, Max(Length(State.Columns), Last + 1));
  for I := First to Last do
    State.Columns[I].Hidden := Hidden;
  SplitGroups(First, Last, Hidden);
end;

function TSheet.RowHeight(Row: Integer): Double;
begin
  Result := -1;
  if Row < Length(State.Rows) then
    Result := State.Rows[Row].Height;
end;

function TSheet.ColumnWidth(Column: Integer): Double;
begin
  Result := -1;
  if Column < Length(State.Columns) then
    Result := State.Columns[Column].Width;
  if Result < 0 then
    Result := State.DefaultWidth;
end;

function TSheet.RowIsHidden(Row: Integer): Boolean;
begin
  Result := (Row < Length(State.Rows)) and State.Rows[Row].Hidden;
end;

function TSheet.ColumnIsHidden(Column: Integer): Boolean;
begin
  Result := (Column < Length(State.Columns)) and State.Columns[Column].Hidden;
end;

function TSheet.UsedArea: TCellArea;
begin
  Result := CellArea(0, 0, Max(0, RowCount - 1), Max(0, State.Width - 1));
end;

function TSheet.MergeAt(Row, Column: Integer; out Area: TCellArea): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(State.Merges) do
    if State.Merges[I].Contains(Row, Column) then
    begin
      Area := State.Merges[I];
      Exit(True);
    end;
  Area := CellArea(Row, Column, Row, Column);
  Result := False;
end;

function TSheet.ArrayAt(Row, Column: Integer): Integer;
begin
  for Result := 0 to High(State.Arrays) do
    if State.Arrays[Result].Area.Contains(Row, Column) then
      Exit;
  Result := -1;
end;

function TSheet.WholeMerges(const Area: TCellArea): TCellArea;
var
  I: Integer;
  Grown: Boolean;
begin
  Result := Area;
  repeat
    Grown := False;
    for I := 0 to High(State.Merges) do
      with State.Merges[I] do
        if Result.Overlaps(State.Merges[I]) and ((Row < Result.Row) or
          (Column < Result.Column) or (LastRow > Result.LastRow) or
          (LastColumn > Result.LastColumn)) then
        begin
          Result := CellArea(Min(Row, Result.Row), Min(Column, Result.Column),
            Max(LastRow, Result.LastRow), Max(LastColumn, Result.LastColumn));
          Grown := True;
        end;
  until not Grown;
end;

end.
