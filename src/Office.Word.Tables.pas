{ Changes of tables in Word documents. A table is read as boxes that go over rows and columns,
  the boxes are changed, and only the rows that differ are written anew. }
unit Office.Word.Tables;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Contnrs, Office.Drawio.Xml, Office.Word.Types, Office.Word.Styles,
  Office.Word.Document;

type
  { Rows and columns of a table that are selected. All of the numbers count from 0, and the last
    ones belong to it. }
  TWordCellRange = record
    Table: TWordTable;
    Top, Left, Bottom, Right: Integer;
    function IsGiven: Boolean;
    function Holds(Cell: TWordCell): Boolean;
    { It is more than one cell. }
    function IsWide: Boolean;
  end;

  TWordBorderSet = (wbAll, wbOutside, wbInside, wbTop, wbBottom, wbLeft, wbRight, wbNone);

{ The cells between the ends of the selection, or the one with the caret. Merged cells are in it
  as a whole. }
function SelectedCells(Document: TWordDocument): TWordCellRange;
{ The innermost table that both are in, or nil }
function CommonTable(A, B: TWordCell): TWordTable;
{ The cell of this table that holds the other one }
function CellInTable(Cell: TWordCell; Table: TWordTable): TWordCell;
{ False when rows or cells are inside of controls. Then their number stays. }
function CanChangeCells(Table: TWordTable): Boolean;

procedure InsertWordTable(Document: TWordDocument; Rows, Cols: Integer);
procedure InsertTableRow(Document: TWordDocument; Below: Boolean);
procedure InsertTableColumn(Document: TWordDocument; Behind: Boolean);
procedure DeleteTableRows(Document: TWordDocument);
procedure DeleteTableColumns(Document: TWordDocument);
procedure DeleteWordTable(Document: TWordDocument);
procedure MergeTableCells(Document: TWordDocument);
{ Every selected cell into these many }
procedure SplitTableCells(Document: TWordDocument; Rows, Cols: Integer);

{ Changes the w:tcPr of the selected cells }
procedure FormatCells(Document: TWordDocument; const Changes: array of TWordPropChange);
{ Changes the w:trPr of the selected rows }
procedure FormatRows(Document: TWordDocument; const Changes: array of TWordPropChange);
{ Changes the w:tblPr }
procedure FormatTable(Document: TWordDocument; const Changes: array of TWordPropChange);
{ Size in eighths of a point. Color is six digits or "auto". }
procedure SetCellBorders(Document: TWordDocument; Which: TWordBorderSet; const Style: string;
  Size: Integer; const Color: string);
{ Moves the line behind a column. The last one makes the table wider. }
procedure MoveColumnEdge(Document: TWordDocument; Table: TWordTable; Col, By: Integer);
procedure SetRowHeight(Document: TWordDocument; Table: TWordTable; Row, Height: Integer);
{ All selected columns get the same width. }
procedure EvenColumns(Document: TWordDocument);
{ Selects the text of the next cell, or of the one before. False at the end of the table. }
function SelectNextCell(Document: TWordDocument; Forward: Boolean): Boolean;

{ What a cell looks like after all that the table and its style say. Cell may be nil for the
  margins of the table itself. }
function CellMarginsOf(Table: TWordTable; Cell: TWordCell): TWordMargins;
{ Six hex digits, or empty }
function CellFillOf(Theme: TWordTheme; Table: TWordTable; Cell: TWordCell): string;
function CellBorderOf(Theme: TWordTheme; Table: TWordTable; Cell: TWordCell;
  Side: TWordSide): TWordBorder;

implementation

uses
  Math;

const
  { A column cannot be smaller. }
  SmallestColumn = 120;
  { Edges that are nearer than this are the same one. }
  SameEdge = 20;

type
  { A cell with all the rows and columns that it goes over }
  TBox = class
    Row, Col, RowSpan, ColSpan: Integer;
    { The w:tc, and those of the rows below that belong to it }
    Node: TXmlNode;
    Below: TXmlNodes;
  end;

  TGridRow = record
    Node: TXmlNode;
    { Columns without a cell at the start, and whether the row says what is missing at its end }
    Before: Integer;
    HasAfter: Boolean;
  end;

  TTableEditor = class
  private
    FDocument: TWordDocument;
    FTable: TWordTable;
    FBoxes: TObjectList;
    { Those of the row that is written }
    FColumns: TList;
    FRows: array of TGridRow;
    FGrid: array of Integer;
    FGridChanged: Boolean;
    { To find the table again }
    FFirstPara, FDepth: Integer;
    function GetBox(Index: Integer): TBox;
    function CopyCell(From: TXmlNode; WithList: Boolean = True): TXmlNode;
    function BoxAt(Row, Col: Integer): TBox;
    procedure WriteRow(Index: Integer; Parent: TXmlNode);
    procedure SortBoxes;
    procedure CutColumn(Col, Width: Integer);
  public
    constructor Create(Document: TWordDocument; Table: TWordTable);
    destructor Destroy; override;
    procedure InsertRow(At, From: Integer);
    procedure InsertColumn(At, From: Integer);
    procedure DeleteRows(First, Last: Integer);
    procedure DeleteColumns(First, Last: Integer);
    procedure Merge(const Range: TWordCellRange);
    procedure Split(Box: TBox; Rows, Cols: Integer);
    procedure Write;
    { The table as it is after Write }
    function Found: TWordTable;
    procedure CaretTo(Row, Col: Integer);
    property Boxes[Index: Integer]: TBox read GetBox;
  end;

function TWordCellRange.IsGiven: Boolean;
begin
  Result := Table <> nil;
end;

function TWordCellRange.Holds(Cell: TWordCell): Boolean;
begin
  Result := (Cell <> nil) and (Cell.Table = Table) and (Cell.Row >= Top) and
    (Cell.Row <= Bottom) and (Cell.Col >= Left) and (Cell.Col <= Right);
end;

function TWordCellRange.IsWide: Boolean;
var
  Cell: TWordCell;
begin
  Result := False;
  if Table = nil then Exit;
  Cell := Table.CellAt(Top, Left);
  Result := (Cell = nil) or (Cell.Col + Cell.Span - 1 < Right) or
    (Cell.Row + Max(1, Cell.RowSpan) - 1 < Bottom);
end;

function CellInTable(Cell: TWordCell; Table: TWordTable): TWordCell;
begin
  Result := Cell;
  while (Result <> nil) and (Result.Table <> Table) do
    Result := Result.Table.Outer;
end;

function CommonTable(A, B: TWordCell): TWordTable;
begin
  while A <> nil do
  begin
    if CellInTable(B, A.Table) <> nil then
      Exit(A.Table);
    A := A.Table.Outer;
  end;
  Result := nil;
end;

function SelectedCells(Document: TWordDocument): TWordCellRange;
var
  A, B, Cell, Origin: TWordCell;
  Row, I: Integer;
  Grown: Boolean;

  procedure Take(ARow, ACol, RowSpan, Span: Integer);
  begin
    if (ARow < Result.Top) or (ACol < Result.Left) or (ARow + RowSpan - 1 > Result.Bottom) or
      (ACol + Span - 1 > Result.Right) then
      Grown := True;
    Result.Top := Min(Result.Top, ARow);
    Result.Left := Min(Result.Left, ACol);
    Result.Bottom := Max(Result.Bottom, ARow + RowSpan - 1);
    Result.Right := Max(Result.Right, ACol + Span - 1);
  end;

begin
  Result := Default(TWordCellRange);
  A := Document.Story.CellOf(Document.Anchor.Para);
  B := Document.Story.CellOf(Document.Caret.Para);
  Result.Table := CommonTable(A, B);
  if Result.Table = nil then Exit;
  A := CellInTable(A, Result.Table);
  B := CellInTable(B, Result.Table);
  Result.Top := Min(A.Row, B.Row);
  Result.Bottom := Max(A.Row, B.Row);
  Result.Left := Min(A.Col, B.Col);
  Result.Right := Max(A.Col + A.Span, B.Col + B.Span) - 1;
  repeat
    Grown := False;
    for Row := Result.Top to Result.Bottom do
      for Cell in Result.Table.Rows[Row].Cells do
        if (Cell.Col <= Result.Right) and (Cell.Col + Cell.Span > Result.Left) then
        begin
          Origin := Cell;
          I := Row;
          while (Origin <> nil) and (Origin.RowSpan = 0) and (I > 0) do
          begin
            Dec(I);
            Origin := Result.Table.CellAt(I, Cell.Col);
          end;
          if Origin <> nil then
            Take(Origin.Row, Origin.Col, Max(1, Origin.RowSpan), Origin.Span);
        end;
  until not Grown;
end;

function CanChangeCells(Table: TWordTable): Boolean;
var
  Row: TWordRow;
  Cell: TWordCell;
begin
  Result := False;
  if Table = nil then Exit;
  for Row in Table.Rows do
  begin
    if Row.Host.Parent <> Table.Host then Exit;
    for Cell in Row.Cells do
      if Cell.Host.Parent <> Row.Host then Exit;
  end;
  Result := Table.Rows <> nil;
end;

{ TTableEditor }

constructor TTableEditor.Create(Document: TWordDocument; Table: TWordTable);
var
  I, Total: Integer;
  Row: TWordRow;
  Cell, Outer: TWordCell;
  Box: TBox;
begin
  inherited Create;
  FDocument := Document;
  FTable := Table;
  FBoxes := TObjectList.Create;
  FColumns := TList.Create;
  SetLength(FRows, Length(Table.Rows));
  SetLength(FGrid, Table.ColCount);
  Total := 0;
  for I := 0 to High(FGrid) do
  begin
    FGrid[I] := 0;
    if I <= High(Table.Grid) then
      FGrid[I] := Table.Grid[I];
    Inc(Total, FGrid[I]);
  end;
  for I := 0 to High(FGrid) do
    if FGrid[I] <= 0 then
      FGrid[I] := Max(SmallestColumn, Total div Length(FGrid));
  for Row in Table.Rows do
    for Cell in Row.Cells do
      if Cell.RowSpan > 0 then
      begin
        Box := TBox.Create;
        FBoxes.Add(Box);
        Box.Row := Cell.Row;
        Box.Col := Cell.Col;
        Box.RowSpan := Cell.RowSpan;
        Box.ColSpan := Cell.Span;
        Box.Node := Cell.Host.Node;
      end;
  for I := 0 to High(Table.Rows) do
  begin
    Row := Table.Rows[I];
    FRows[I].Node := Row.Host.Node;
    FRows[I].Before := Row.Before;
    FRows[I].HasAfter := ChildOf(Row.Properties, 'w:gridAfter') <> nil;
    for Cell in Row.Cells do
      if Cell.RowSpan = 0 then
      begin
        Box := BoxAt(I, Cell.Col);
        if Box <> nil then
          AddNode(Box.Below, Cell.Host.Node);
      end;
  end;
  FFirstPara := -1;
  if (Table.Rows[0].Cells <> nil) then
    FFirstPara := Table.Rows[0].Cells[0].FirstPara;
  Outer := Table.Outer;
  while Outer <> nil do
  begin
    Inc(FDepth);
    Outer := Outer.Table.Outer;
  end;
end;

destructor TTableEditor.Destroy;
begin
  FBoxes.Free;
  FColumns.Free;
  inherited;
end;

function TTableEditor.GetBox(Index: Integer): TBox;
begin
  Result := TBox(FBoxes[Index]);
end;

function TTableEditor.BoxAt(Row, Col: Integer): TBox;
var
  I: Integer;
begin
  for I := 0 to FBoxes.Count - 1 do
  begin
    Result := Boxes[I];
    if (Row >= Result.Row) and (Row < Result.Row + Result.RowSpan) and (Col >= Result.Col) and
      (Col < Result.Col + Result.ColSpan) then Exit;
  end;
  Result := nil;
end;

function CompareBoxes(A, B: Pointer): Integer;
begin
  Result := TBox(A).Row - TBox(B).Row;
  if Result = 0 then
    Result := TBox(A).Col - TBox(B).Col;
end;

procedure TTableEditor.SortBoxes;
begin
  FBoxes.Sort(CompareBoxes);
end;

{ An empty cell that looks like another one }
function TTableEditor.CopyCell(From: TXmlNode; WithList: Boolean): TXmlNode;
var
  Node, Para, PPr: TXmlNode;
begin
  Result := FDocument.Parse('<w:tc><w:p/></w:tc>');
  if From = nil then Exit;
  Node := From.Child('w:tcPr');
  if Node <> nil then
  begin
    InsertNode(Result.Items, 0, FDocument.CopyTree(Node));
    Result.ItemsChanged := True;
  end;
  Para := From.Child('w:p');
  if Para = nil then Exit;
  PPr := Para.Child('w:pPr');
  if PPr = nil then Exit;
  PPr := FDocument.CopyTree(PPr);
  FDocument.ChangeProp(PPr, DropProp('w:sectPr'), PPrOrder);
  FDocument.ChangeProp(PPr, DropProp('w:pPrChange'), PPrOrder);
  if not WithList then
    FDocument.ChangeProp(PPr, DropProp('w:numPr'), PPrOrder);
  Para := Result.Child('w:p');
  AddNode(Para.Items, PPr);
  Para.ItemsChanged := True;
  Result.ItemsChanged := True;
end;

procedure TTableEditor.InsertRow(At, From: Integer);
var
  I: Integer;
  Box, Made: TBox;
  Old, Props: TXmlNode;
  Row: TGridRow;
  Fresh: TObjectList;
begin
  Fresh := TObjectList.Create(False);
  try
    for I := 0 to FBoxes.Count - 1 do
    begin
      Box := Boxes[I];
      if (Box.Row < At) and (Box.Row + Box.RowSpan > At) then
        Inc(Box.RowSpan)
      else if (From >= Box.Row) and (From < Box.Row + Box.RowSpan) then
      begin
        Made := TBox.Create;
        Made.Row := At;
        Made.Col := Box.Col;
        Made.RowSpan := 1;
        Made.ColSpan := Box.ColSpan;
        Made.Node := CopyCell(Box.Node);
        Fresh.Add(Made);
      end;
      if Box.Row >= At then
        Inc(Box.Row);
    end;
    for I := 0 to Fresh.Count - 1 do
      FBoxes.Add(Fresh[I]);
  finally
    Fresh.Free;
  end;
  Row := FRows[From];
  Old := Row.Node;
  Row.Node := FDocument.Parse('<w:tr/>');
  Props := Old.Child('w:trPr');
  if Props <> nil then
  begin
    Props := FDocument.CopyTree(Props);
    FDocument.ChangeProp(Props, DropProp('w:tblHeader'), []);
    FDocument.ChangeProp(Props, DropProp('w:ins'), []);
    FDocument.ChangeProp(Props, DropProp('w:del'), []);
    AddNode(Row.Node.Items, Props);
    Row.Node.ItemsChanged := True;
  end;
  Insert([Row], FRows, At);
end;

procedure TTableEditor.InsertColumn(At, From: Integer);
var
  I, J, Old, New: Integer;
  Box, Made: TBox;
  Fresh: TObjectList;
begin
  Old := 0;
  for I := 0 to High(FGrid) do
    Inc(Old, FGrid[I]);
  Insert([FGrid[From]], FGrid, At);
  Fresh := TObjectList.Create(False);
  try
    for I := 0 to FBoxes.Count - 1 do
    begin
      Box := Boxes[I];
      if (Box.Col < At) and (Box.Col + Box.ColSpan > At) then
        Inc(Box.ColSpan)
      else if (From >= Box.Col) and (From < Box.Col + Box.ColSpan) then
        for J := Box.Row to Box.Row + Box.RowSpan - 1 do
        begin
          Made := TBox.Create;
          Made.Row := J;
          Made.Col := At;
          Made.RowSpan := 1;
          Made.ColSpan := 1;
          Made.Node := CopyCell(Box.Node);
          Fresh.Add(Made);
        end;
      if Box.Col >= At then
        Inc(Box.Col);
    end;
    for I := 0 to Fresh.Count - 1 do
      FBoxes.Add(Fresh[I]);
  finally
    Fresh.Free;
  end;
  for I := 0 to High(FRows) do
    if FRows[I].Before >= At then
      if (FRows[I].Before > At) or (At > From) then
        Inc(FRows[I].Before);
  { The table stays as wide as it was. }
  New := Old + FGrid[At];
  for I := 0 to High(FGrid) do
    FGrid[I] := Max(SmallestColumn, Round(FGrid[I] / New * Old));
  FGridChanged := True;
end;

procedure TTableEditor.DeleteRows(First, Last: Integer);
var
  I, Gone: Integer;
  Box: TBox;
begin
  for I := FBoxes.Count - 1 downto 0 do
  begin
    Box := Boxes[I];
    Gone := Max(0, Min(Last, Box.Row + Box.RowSpan - 1) - Max(First, Box.Row) + 1);
    if Gone = Box.RowSpan then
    begin
      FBoxes.Delete(I);
      Continue;
    end;
    Dec(Box.RowSpan, Gone);
    if Box.Row > Last then
      Dec(Box.Row, Last - First + 1)
    else if Box.Row > First then
      Box.Row := First;
  end;
  Delete(FRows, First, Last - First + 1);
end;

procedure TTableEditor.DeleteColumns(First, Last: Integer);
var
  I, Gone: Integer;
  Box: TBox;
begin
  for I := FBoxes.Count - 1 downto 0 do
  begin
    Box := Boxes[I];
    Gone := Max(0, Min(Last, Box.Col + Box.ColSpan - 1) - Max(First, Box.Col) + 1);
    if Gone = Box.ColSpan then
    begin
      FBoxes.Delete(I);
      Continue;
    end;
    Dec(Box.ColSpan, Gone);
    if Box.Col > Last then
      Dec(Box.Col, Last - First + 1)
    else if Box.Col > First then
      Box.Col := First;
  end;
  for I := 0 to High(FRows) do
    Dec(FRows[I].Before, Max(0, Min(Last + 1, FRows[I].Before) - Min(First, FRows[I].Before)));
  Delete(FGrid, First, Last - First + 1);
  FGridChanged := True;
end;

function IsEmptyPara(Node: TXmlNode): Boolean;
begin
  Result := (Node.Name = 'w:p') and (Length(Node.Items) - Ord(Node.Child('w:pPr') <> nil) = 0);
end;

{ The contents of the cells one below the other }
procedure TTableEditor.Merge(const Range: TWordCellRange);
var
  I: Integer;
  Box, Main: TBox;
  Item: TXmlNode;
  Fresh: Boolean;
begin
  SortBoxes;
  Main := nil;
  Fresh := False;
  I := 0;
  while I < FBoxes.Count do
  begin
    Box := Boxes[I];
    if (Box.Row < Range.Top) or (Box.Row > Range.Bottom) or (Box.Col < Range.Left) or
      (Box.Col > Range.Right) then
    begin
      Inc(I);
      Continue;
    end;
    if Main = nil then
    begin
      Main := Box;
      Main.Node := FDocument.CopyTree(Box.Node);
      Main.Node.ItemsChanged := True;
      Main.Below := nil;
      Fresh := True;
      for Item in Main.Node.Items do
        if (Item.Kind = xnElement) and (Item.Name <> 'w:tcPr') and not IsEmptyPara(Item) then
          Fresh := False;
      Inc(I);
      Continue;
    end;
    for Item in Box.Node.Items do
    begin
      if (Item.Kind <> xnElement) or (Item.Name = 'w:tcPr') or IsEmptyPara(Item) then Continue;
      if Fresh and (Main.Node.Child('w:p') <> nil) then
        RemoveElement(Main.Node.Items, Main.Node.Child('w:p'));
      Fresh := False;
      AddNode(Main.Node.Items, Item);
    end;
    FBoxes.Delete(I);
  end;
  if Main = nil then Exit;
  Main.Row := Range.Top;
  Main.Col := Range.Left;
  Main.RowSpan := Range.Bottom - Range.Top + 1;
  Main.ColSpan := Range.Right - Range.Left + 1;
  { A cell ends with a paragraph. }
  if Main.Node.Items[LastElement(Main.Node.Items)].Name <> 'w:p' then
    AddNode(Main.Node.Items, FDocument.Parse('<w:p/>'));
end;

{ Makes two columns of one. Width is that of the first. }
procedure TTableEditor.CutColumn(Col, Width: Integer);
var
  I: Integer;
  Box: TBox;
begin
  Insert([FGrid[Col] - Width], FGrid, Col + 1);
  FGrid[Col] := Width;
  for I := 0 to FBoxes.Count - 1 do
  begin
    Box := Boxes[I];
    if Box.Col > Col then
      Inc(Box.Col)
    else if Box.Col + Box.ColSpan > Col then
      Inc(Box.ColSpan);
  end;
  for I := 0 to High(FRows) do
    if FRows[I].Before > Col then
      Inc(FRows[I].Before);
  FGridChanged := True;
end;

procedure TTableEditor.Split(Box: TBox; Rows, Cols: Integer);
var
  I, J, K, Total, Wanted, At, Row, Count: Integer;
  Edges, Heights: array of Integer;
  Made, Other: TBox;
  RowAt: TGridRow;
begin
  { The lines between the new columns. One that is there already is taken. }
  Total := 0;
  for I := Box.Col to Box.Col + Box.ColSpan - 1 do
    Inc(Total, FGrid[I]);
  SetLength(Edges, Cols + 1);
  Edges[0] := Box.Col;
  for I := 1 to Cols - 1 do
  begin
    Wanted := Round(Total / Cols * I);
    At := 0;
    J := Box.Col;
    while (J < Box.Col + Box.ColSpan - 1) and (At + FGrid[J] <= Wanted + SameEdge) do
    begin
      Inc(At, FGrid[J]);
      Inc(J);
    end;
    if (Abs(At - Wanted) > SameEdge) or (J <= Edges[I - 1]) then
    begin
      CutColumn(J, EnsureRange(Wanted - At, 1, Max(1, FGrid[J] - 1)));
      Inc(J);
    end;
    Edges[I] := J;
  end;
  Edges[Cols] := Box.Col + Box.ColSpan;
  { New rows below, in which all others go on }
  while Box.RowSpan < Rows do
  begin
    Row := Box.Row + Box.RowSpan - 1;
    for I := 0 to FBoxes.Count - 1 do
    begin
      Other := Boxes[I];
      if Other.Row > Row then
        Inc(Other.Row)
      else if Other.Row + Other.RowSpan > Row then
        Inc(Other.RowSpan);
    end;
    RowAt := FRows[Row];
    RowAt.Node := FDocument.Parse('<w:tr/>');
    if FRows[Row].Node.Child('w:trPr') <> nil then
    begin
      AddNode(RowAt.Node.Items, FDocument.CopyTree(FRows[Row].Node.Child('w:trPr')));
      RowAt.Node.ItemsChanged := True;
    end;
    Insert([RowAt], FRows, Row + 1);
  end;
  SetLength(Heights, Rows + 1);
  Count := Box.RowSpan;
  for I := 0 to Rows do
    Heights[I] := Box.Row + Count * I div Rows;
  K := FBoxes.Count;
  for I := 0 to Rows - 1 do
    for J := 0 to Cols - 1 do
      if (I > 0) or (J > 0) then
      begin
        Made := TBox.Create;
        Made.Row := Heights[I];
        Made.RowSpan := Heights[I + 1] - Heights[I];
        Made.Col := Edges[J];
        Made.ColSpan := Edges[J + 1] - Edges[J];
        Made.Node := CopyCell(Box.Node);
        FBoxes.Insert(K, Made);
        Inc(K);
      end;
  Box.RowSpan := Heights[1] - Heights[0];
  Box.ColSpan := Edges[1] - Edges[0];
end;

{ The w:tr with the cells that the boxes say }
procedure TTableEditor.WriteRow(Index: Integer; Parent: TXmlNode);
var
  I, J, Col, Width, After: Integer;
  Box: TBox;
  Row, Cell, Props: TXmlNode;
  Items: TXmlNodes;
  Merge: string;

  { Whether the cell says the same already }
  function Fits(Cell: TXmlNode): Boolean;
  var
    Props, Node: TXmlNode;
    Was: string;
  begin
    Props := Cell.Child('w:tcPr');
    Was := '';
    Node := ChildOf(Props, 'w:vMerge');
    if Node <> nil then
      Was := Node.Attribute('w:val', 'continue');
    Result := (WholeOf(ValOf(Props, 'w:gridSpan'), 1) = Box.ColSpan) and (Was = Merge) and
      (not FGridChanged or (ValOf(Props, 'w:hMerge') = '') and
      (ChildOf(Props, 'w:tcW') = nil));
  end;

begin
  Row := FRows[Index].Node;
  Items := nil;
  { In the order of the columns }
  FColumns.Clear;
  for I := 0 to FBoxes.Count - 1 do
    if (Index >= Boxes[I].Row) and (Index < Boxes[I].Row + Boxes[I].RowSpan) then
    begin
      J := FColumns.Count;
      while (J > 0) and (TBox(FColumns[J - 1]).Col > Boxes[I].Col) do
        Dec(J);
      FColumns.Insert(J, Boxes[I]);
    end;
  Col := FRows[Index].Before;
  for I := 0 to FColumns.Count - 1 do
  begin
    Box := TBox(FColumns[I]);
    Merge := '';
    if Index > Box.Row then
      Merge := 'continue'
    else if Box.RowSpan > 1 then
      Merge := 'restart';
    if Index = Box.Row then
      Cell := Box.Node
    else if Index - Box.Row - 1 <= High(Box.Below) then
      Cell := Box.Below[Index - Box.Row - 1]
    else
      { Nobody sees what is in it, so that it must not count in a list. }
      Cell := CopyCell(Box.Node, False);
    if not Fits(Cell) then
    begin
      Width := 0;
      for J := Box.Col to Box.Col + Box.ColSpan - 1 do
        Inc(Width, FGrid[J]);
      Cell := FDocument.Pool.Copy(Cell);
      Props := FDocument.PropsOf(Cell, 'w:tcPr');
      if FGridChanged then
        FDocument.ChangeProp(Props, SetProp('w:tcW', ['w:w', IntToStr(Width), 'w:type', 'dxa']),
          TcPrOrder);
      if Box.ColSpan > 1 then
        FDocument.ChangeProp(Props, SetProp('w:gridSpan', ['w:val', IntToStr(Box.ColSpan)]),
          TcPrOrder)
      else
        FDocument.ChangeProp(Props, DropProp('w:gridSpan'), TcPrOrder);
      if Merge = '' then
        FDocument.ChangeProp(Props, DropProp('w:vMerge'), TcPrOrder)
      else if Merge = 'restart' then
        FDocument.ChangeProp(Props, SetProp('w:vMerge', ['w:val', 'restart']), TcPrOrder)
      else
        FDocument.ChangeProp(Props, SetProp('w:vMerge', []), TcPrOrder);
    end;
    AddNode(Items, Cell);
    Col := Max(Col, Box.Col + Box.ColSpan);
  end;
  { Nothing to do when the cells are the same nodes }
  J := 0;
  for I := 0 to High(Row.Items) do
    if Row.Items[I].Name = 'w:tc' then
    begin
      if (J > High(Items)) or (Items[J] <> Row.Items[I]) then
      begin
        J := -1;
        Break;
      end;
      Inc(J);
    end;
  After := Length(FGrid) - Col;
  if (J <> Length(Items)) or FGridChanged then
  begin
    Row := FDocument.Pool.Copy(Row);
    Row.ItemsChanged := True;
    J := -1;
    for I := High(Row.Items) downto 0 do
      if Row.Items[I].Name = 'w:tc' then
      begin
        RemoveNodes(Row.Items, I, 1);
        J := I;
      end;
    if J < 0 then
      J := Length(Row.Items);
    for I := 0 to High(Items) do
      InsertNode(Row.Items, J + I, Items[I]);
    if (FRows[Index].Before > 0) or FRows[Index].HasAfter then
    begin
      Props := FDocument.PropsOf(Row, 'w:trPr');
      if FRows[Index].Before > 0 then
        FDocument.ChangeProp(Props, SetProp('w:gridBefore', ['w:val',
          IntToStr(FRows[Index].Before)]), [])
      else
        FDocument.ChangeProp(Props, DropProp('w:gridBefore'), []);
      if After > 0 then
        FDocument.ChangeProp(Props, SetProp('w:gridAfter', ['w:val', IntToStr(After)]), [])
      else
        FDocument.ChangeProp(Props, DropProp('w:gridAfter'), []);
    end;
  end;
  AddNode(Parent.Items, Row);
end;

procedure TTableEditor.Write;
var
  Node, Grid, Item, Tail: TXmlNode;
  Rest: TXmlNodes;
  I: Integer;
  Seen: Boolean;
begin
  SortBoxes;
  { A row in which no cell begins cannot be. }
  for I := High(FRows) downto 0 do
    if (BoxAt(I, FRows[I].Before) = nil) and (Length(FRows) > 1) then
      DeleteRows(I, I);
  Node := FDocument.OwnNode(FTable.Host);
  if FGridChanged then
  begin
    Grid := FDocument.Parse('<w:tblGrid/>');
    for I := 0 to High(FGrid) do
      AddNode(Grid.Items, FDocument.Pool.NewElement('w:gridCol', ['w:w', IntToStr(FGrid[I])]));
    Grid.ItemsChanged := True;
    Item := Node.Child('w:tblGrid');
    if Item <> nil then
      Node.Items[Node.IndexOf(Item)] := Grid
    else
      InsertNode(Node.Items, Node.IndexOf(Node.Child('w:tblPr')) + 1, Grid);
  end;
  Rest := Copy(Node.Items, 0, Length(Node.Items));
  Node.Items := nil;
  Seen := False;
  for Tail in Rest do
    if Tail.Name <> 'w:tr' then
      AddNode(Node.Items, Tail)
    else if not Seen then
    begin
      Seen := True;
      for I := 0 to High(FRows) do
        WriteRow(I, Node);
    end;
  Node.ItemsChanged := True;
  FDocument.Renew;
end;

function TTableEditor.Found: TWordTable;
var
  Cell: TWordCell;
  Depth: Integer;
begin
  Result := nil;
  Cell := FDocument.Story.CellOf(FDocument.Place(FFirstPara, 0).Para);
  if Cell = nil then Exit;
  Depth := -1;
  Result := Cell.Table;
  while Cell <> nil do
  begin
    Inc(Depth);
    Cell := Cell.Table.Outer;
  end;
  while (Depth > FDepth) and (Result.Outer <> nil) do
  begin
    Result := Result.Outer.Table;
    Dec(Depth);
  end;
end;

procedure TTableEditor.CaretTo(Row, Col: Integer);
var
  Table: TWordTable;
  Cell: TWordCell;
  At: TWordPlace;
begin
  Table := Found;
  if Table = nil then Exit;
  Row := EnsureRange(Row, 0, High(Table.Rows));
  Cell := Table.CellAt(Row, EnsureRange(Col, 0, Table.ColCount - 1));
  while (Cell <> nil) and (Cell.RowSpan = 0) and (Row > 0) do
  begin
    Dec(Row);
    Cell := Table.CellAt(Row, Cell.Col);
  end;
  if Cell = nil then Exit;
  At := FDocument.Place(Cell.FirstPara, 0);
  FDocument.Select(At, At);
end;

{ Commands }

procedure InsertWordTable(Document: TWordDocument; Rows, Cols: Integer);
const
  Sides: array[0..5] of string = ('top', 'left', 'bottom', 'right', 'insideH', 'insideV');
var
  Xml, Row, Side: string;
  I, Width, Column: Integer;
  Cell: TWordCell;
  Section: TWordSection;
begin
  Rows := EnsureRange(Rows, 1, 200);
  Cols := EnsureRange(Cols, 1, 63);
  Document.BeginEdit;
  try
    Document.DeleteSelection;
    Cell := Document.Story.CellOf(Document.Caret.Para);
    if (Cell <> nil) and (Cell.Col + Cell.Span <= Length(Cell.Table.Grid)) then
    begin
      Width := -216;
      for I := Cell.Col to Cell.Col + Cell.Span - 1 do
        Inc(Width, Cell.Table.Grid[I]);
    end
    else
    begin
      Section := Document.Sections[0];
      if Document.Story = Document.Body then
        Section := Document.Sections[Document.SectionOf(Document.Caret.Para)];
      Width := Section.Width - Section.Left - Section.Right;
      if Length(Section.Columns) > 1 then
        Width := Section.Columns[0];
    end;
    Column := Max(SmallestColumn, Width div Cols);
    Xml := '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>';
    for Side in Sides do
      Xml := Xml + '<w:' + Side + ' w:val="single" w:sz="4" w:space="0" w:color="auto"/>';
    Xml := Xml + '</w:tblBorders><w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid>';
    Row := '<w:tr>';
    for I := 1 to Cols do
    begin
      Xml := Xml + '<w:gridCol w:w="' + IntToStr(Column) + '"/>';
      Row := Row + '<w:tc><w:tcPr><w:tcW w:w="' + IntToStr(Column) +
        '" w:type="dxa"/></w:tcPr><w:p/></w:tc>';
    end;
    Xml := Xml + '</w:tblGrid>';
    for I := 1 to Rows do
      Xml := Xml + Row + '</w:tr>';
    Document.InsertBlock(Xml + '</w:tbl>');
  finally
    Document.EndEdit;
  end;
end;

procedure InsertTableRow(Document: TWordDocument; Below: Boolean);
var
  Range: TWordCellRange;
  Editor: TTableEditor;
begin
  Range := SelectedCells(Document);
  if not CanChangeCells(Range.Table) then Exit;
  Editor := TTableEditor.Create(Document, Range.Table);
  Document.BeginEdit;
  try
    if Below then
      Editor.InsertRow(Range.Bottom + 1, Range.Bottom)
    else
      Editor.InsertRow(Range.Top, Range.Top);
    Editor.Write;
    Editor.CaretTo(IfThen(Below, Range.Bottom + 1, Range.Top), Range.Left);
  finally
    Document.EndEdit;
    Editor.Free;
  end;
end;

procedure InsertTableColumn(Document: TWordDocument; Behind: Boolean);
var
  Range: TWordCellRange;
  Editor: TTableEditor;
begin
  Range := SelectedCells(Document);
  if not CanChangeCells(Range.Table) or (Range.Table.ColCount >= 63) then Exit;
  Editor := TTableEditor.Create(Document, Range.Table);
  Document.BeginEdit;
  try
    if Behind then
      Editor.InsertColumn(Range.Right + 1, Range.Right)
    else
      Editor.InsertColumn(Range.Left, Range.Left);
    Editor.Write;
    Editor.CaretTo(Range.Top, IfThen(Behind, Range.Right + 1, Range.Left));
  finally
    Document.EndEdit;
    Editor.Free;
  end;
end;

procedure DeleteWordTable(Document: TWordDocument);
var
  Range: TWordCellRange;
  Node, Parent: TXmlNode;
  At, First: Integer;
  Place: TWordPlace;
begin
  Range := SelectedCells(Document);
  if not Range.IsGiven then Exit;
  Document.BeginEdit;
  try
    First := Range.Table.Rows[0].Cells[0].FirstPara;
    Node := Range.Table.Host.Node;
    Parent := Document.OwnNode(Range.Table.Host.Parent);
    At := Parent.IndexOf(Node);
    RemoveNodes(Parent.Items, At, 1);
    { There must be a paragraph where it was. }
    while (At <= High(Parent.Items)) and (Parent.Items[At].Kind <> xnElement) do
      Inc(At);
    if (At > High(Parent.Items)) or (Parent.Items[At].Name = 'w:sectPr') then
      InsertNode(Parent.Items, At, Document.Parse('<w:p/>'));
    Document.Renew;
    Place := Document.Place(First, 0);
    Document.Select(Place, Place);
  finally
    Document.EndEdit;
  end;
end;

procedure DeleteTableRows(Document: TWordDocument);
var
  Range: TWordCellRange;
  Editor: TTableEditor;
begin
  Range := SelectedCells(Document);
  if not CanChangeCells(Range.Table) then Exit;
  if (Range.Top = 0) and (Range.Bottom = High(Range.Table.Rows)) then
  begin
    DeleteWordTable(Document);
    Exit;
  end;
  Editor := TTableEditor.Create(Document, Range.Table);
  Document.BeginEdit;
  try
    Editor.DeleteRows(Range.Top, Range.Bottom);
    Editor.Write;
    Editor.CaretTo(Range.Top, Range.Left);
  finally
    Document.EndEdit;
    Editor.Free;
  end;
end;

procedure DeleteTableColumns(Document: TWordDocument);
var
  Range: TWordCellRange;
  Editor: TTableEditor;
begin
  Range := SelectedCells(Document);
  if not CanChangeCells(Range.Table) then Exit;
  if (Range.Left = 0) and (Range.Right >= Range.Table.ColCount - 1) then
  begin
    DeleteWordTable(Document);
    Exit;
  end;
  Editor := TTableEditor.Create(Document, Range.Table);
  Document.BeginEdit;
  try
    Editor.DeleteColumns(Range.Left, Range.Right);
    Editor.Write;
    Editor.CaretTo(Range.Top, Range.Left);
  finally
    Document.EndEdit;
    Editor.Free;
  end;
end;

procedure MergeTableCells(Document: TWordDocument);
var
  Range: TWordCellRange;
  Editor: TTableEditor;
begin
  Range := SelectedCells(Document);
  if not Range.IsWide or not CanChangeCells(Range.Table) then Exit;
  Editor := TTableEditor.Create(Document, Range.Table);
  Document.BeginEdit;
  try
    Editor.Merge(Range);
    Editor.Write;
    Editor.CaretTo(Range.Top, Range.Left);
  finally
    Document.EndEdit;
    Editor.Free;
  end;
end;

procedure SplitTableCells(Document: TWordDocument; Rows, Cols: Integer);
var
  Range: TWordCellRange;
  Editor: TTableEditor;
  Chosen: TList;
  I: Integer;
  Box: TBox;
begin
  Range := SelectedCells(Document);
  if not CanChangeCells(Range.Table) then Exit;
  Rows := EnsureRange(Rows, 1, 50);
  Cols := EnsureRange(Cols, 1, 20);
  Editor := TTableEditor.Create(Document, Range.Table);
  Chosen := TList.Create;
  Document.BeginEdit;
  try
    for I := 0 to Editor.FBoxes.Count - 1 do
    begin
      Box := Editor.Boxes[I];
      if (Box.Row >= Range.Top) and (Box.Row <= Range.Bottom) and (Box.Col >= Range.Left) and
        (Box.Col <= Range.Right) then
        Chosen.Add(Box);
    end;
    for I := Chosen.Count - 1 downto 0 do
      if Length(Editor.FGrid) + Cols <= 63 then
        Editor.Split(TBox(Chosen[I]), Rows, Cols);
    Editor.Write;
    Editor.CaretTo(Range.Top, Range.Left);
  finally
    Document.EndEdit;
    Chosen.Free;
    Editor.Free;
  end;
end;

procedure ChangeAll(Document: TWordDocument; Host: TWordHost; const Name: string;
  const Changes: array of TWordPropChange; const Order: array of string);
var
  Props: TXmlNode;
  I: Integer;
begin
  Props := Document.PropsOf(Document.OwnNode(Host), Name);
  for I := 0 to High(Changes) do
    Document.ChangeProp(Props, Changes[I], Order);
end;

procedure FormatCells(Document: TWordDocument; const Changes: array of TWordPropChange);
var
  Range: TWordCellRange;
  Row: Integer;
  Cell: TWordCell;
begin
  Range := SelectedCells(Document);
  if not Range.IsGiven then Exit;
  Document.BeginEdit;
  try
    for Row := Range.Top to Range.Bottom do
      for Cell in Range.Table.Rows[Row].Cells do
        if Range.Holds(Cell) then
          ChangeAll(Document, Cell.Host, 'w:tcPr', Changes, TcPrOrder);
    Document.Renew;
  finally
    Document.EndEdit;
  end;
end;

procedure FormatRows(Document: TWordDocument; const Changes: array of TWordPropChange);
var
  Range: TWordCellRange;
  Row: Integer;
begin
  Range := SelectedCells(Document);
  if not Range.IsGiven then Exit;
  Document.BeginEdit;
  try
    for Row := Range.Top to Range.Bottom do
      ChangeAll(Document, Range.Table.Rows[Row].Host, 'w:trPr', Changes, []);
    Document.Renew;
  finally
    Document.EndEdit;
  end;
end;

procedure FormatTable(Document: TWordDocument; const Changes: array of TWordPropChange);
var
  Range: TWordCellRange;
begin
  Range := SelectedCells(Document);
  if not Range.IsGiven then Exit;
  Document.BeginEdit;
  try
    ChangeAll(Document, Range.Table.Host, 'w:tblPr', Changes, TblPrOrder);
    Document.Renew;
  finally
    Document.EndEdit;
  end;
end;

procedure SetCellBorders(Document: TWordDocument; Which: TWordBorderSet; const Style: string;
  Size: Integer; const Color: string);
const
  SideOrder: array[0..3] of string = ('w:top', 'w:left', 'w:bottom', 'w:right');
var
  Range: TWordCellRange;
  Row, LastRow, LastCol: Integer;
  Cell: TWordCell;

  procedure Put(Cell: TWordCell; const Side: string);
  var
    Props, Borders: TXmlNode;
  begin
    Props := Document.PropsOf(Document.OwnNode(Cell.Host), 'w:tcPr');
    if Props.Child('w:tcBorders') = nil then
      Document.PutProp(Props, Document.Pool.NewElement('w:tcBorders', []), TcPrOrder);
    Borders := Document.PropsOf(Props, 'w:tcBorders');
    if Which = wbNone then
      Document.ChangeProp(Borders, SetProp(Side, ['w:val', 'nil']), SideOrder)
    else
      Document.ChangeProp(Borders, SetProp(Side, ['w:val', Style, 'w:sz', IntToStr(Size),
        'w:space', '0', 'w:color', Color]), SideOrder);
  end;

  { The neighbor says the same about the line between both. }
  procedure Both(const Side, Facing: string; Outer: Boolean; NextRow, NextCol: Integer);
  var
    Other: TWordCell;
    Wanted: Boolean;
  begin
    case Which of
      wbAll, wbNone: Wanted := True;
      wbOutside: Wanted := Outer;
      wbInside: Wanted := not Outer;
      wbTop: Wanted := Outer and (Side = 'w:top');
      wbBottom: Wanted := Outer and (Side = 'w:bottom');
      wbLeft: Wanted := Outer and (Side = 'w:left');
    else
      Wanted := Outer and (Side = 'w:right');
    end;
    if not Wanted then Exit;
    Put(Cell, Side);
    if not Outer then Exit;
    Other := Range.Table.CellAt(NextRow, NextCol);
    if Other <> nil then
      Put(Other, Facing);
  end;

begin
  Range := SelectedCells(Document);
  if not Range.IsGiven then Exit;
  Document.BeginEdit;
  try
    for Row := Range.Top to Range.Bottom do
      for Cell in Range.Table.Rows[Row].Cells do
      begin
        if not Range.Holds(Cell) then Continue;
        LastRow := Row + Max(1, Cell.RowSpan) - 1;
        LastCol := Cell.Col + Cell.Span - 1;
        if Cell.RowSpan > 0 then
          Both('w:top', 'w:bottom', Row = Range.Top, Row - 1, Cell.Col);
        Both('w:left', 'w:right', Cell.Col = Range.Left, Row, Cell.Col - 1);
        if (Cell.RowSpan <> 0) or (Row = Range.Bottom) then
          Both('w:bottom', 'w:top', LastRow = Range.Bottom, LastRow + 1, Cell.Col);
        Both('w:right', 'w:left', LastCol = Range.Right, Row, LastCol + 1);
      end;
    Document.Renew;
  finally
    Document.EndEdit;
  end;
end;

procedure MoveColumnEdge(Document: TWordDocument; Table: TWordTable; Col, By: Integer);
var
  Editor: TTableEditor;
  Place, From: TWordPlace;
begin
  if not CanChangeCells(Table) or (Col < 0) or (Col >= Table.ColCount) then Exit;
  Editor := TTableEditor.Create(Document, Table);
  Place := Document.Caret;
  From := Document.Anchor;
  try
    By := Max(By, SmallestColumn - Editor.FGrid[Col]);
    if Col < High(Editor.FGrid) then
      By := Min(By, Editor.FGrid[Col + 1] - SmallestColumn);
    if By = 0 then Exit;
    Document.BeginEdit;
    try
      Inc(Editor.FGrid[Col], By);
      if Col < High(Editor.FGrid) then
        Dec(Editor.FGrid[Col + 1], By)
      else if ValOf(Table.Properties, 'w:tblLayout') = '' then
        { The width of the whole table changes. }
        ChangeAll(Document, Table.Host, 'w:tblPr', [SetProp('w:tblW', ['w:w', '0', 'w:type',
          'auto'])], TblPrOrder);
      Editor.FGridChanged := True;
      Editor.Write;
      Document.Select(From, Place);
    finally
      Document.EndEdit;
    end;
  finally
    Editor.Free;
  end;
end;

procedure SetRowHeight(Document: TWordDocument; Table: TWordTable; Row, Height: Integer);
begin
  if (Row < 0) or (Row > High(Table.Rows)) then Exit;
  Document.BeginEdit;
  try
    ChangeAll(Document, Table.Rows[Row].Host, 'w:trPr', [MergeProp('w:trHeight', ['w:val',
      IntToStr(Max(0, Height))])], []);
    Document.Renew;
  finally
    Document.EndEdit;
  end;
end;

procedure EvenColumns(Document: TWordDocument);
var
  Range: TWordCellRange;
  Editor: TTableEditor;
  I, Total: Integer;
  Place, From: TWordPlace;
begin
  Range := SelectedCells(Document);
  if not CanChangeCells(Range.Table) then Exit;
  Place := Document.Caret;
  From := Document.Anchor;
  if Range.Left = Range.Right then
  begin
    Range.Left := 0;
    Range.Right := Range.Table.ColCount - 1;
  end;
  Editor := TTableEditor.Create(Document, Range.Table);
  Document.BeginEdit;
  try
    Total := 0;
    for I := Range.Left to Range.Right do
      Inc(Total, Editor.FGrid[I]);
    for I := Range.Left to Range.Right do
      Editor.FGrid[I] := Total div (Range.Right - Range.Left + 1);
    Editor.FGridChanged := True;
    Editor.Write;
    Document.Select(From, Place);
  finally
    Document.EndEdit;
    Editor.Free;
  end;
end;

function SelectNextCell(Document: TWordDocument; Forward: Boolean): Boolean;
var
  Cell: TWordCell;
  Row, Index, Last: Integer;
  Table: TWordTable;
begin
  Result := False;
  Cell := Document.Story.CellOf(Document.Caret.Para);
  if Cell = nil then Exit;
  Table := Cell.Table;
  Row := Cell.Row;
  Index := 0;
  while Table.Rows[Row].Cells[Index] <> Cell do
    Inc(Index);
  repeat
    if Forward then
      Inc(Index)
    else
      Dec(Index);
    if (Index < 0) or (Index > High(Table.Rows[Row].Cells)) then
    begin
      if Forward then
        Inc(Row)
      else
        Dec(Row);
      if (Row < 0) or (Row > High(Table.Rows)) then Exit;
      Index := 0;
      if not Forward then
        Index := High(Table.Rows[Row].Cells);
      if Index < 0 then Exit;
    end;
    Cell := Table.Rows[Row].Cells[Index];
  until Cell.RowSpan > 0;
  Last := Cell.LastPara;
  if Last < 0 then Exit;
  Document.Select(WordPlace(Cell.FirstPara, 0), WordPlace(Last,
    Length(Document.Story.Text(Last))));
  Result := True;
end;

function CellMarginsOf(Table: TWordTable; Cell: TWordCell): TWordMargins;
begin
  Result.Clear;
  Result.Top := 0;
  Result.Bottom := 0;
  Result.Left := 108;
  Result.Right := 108;
  if Table.Style <> nil then
    Result.Apply(Table.Style.CellMargins);
  Result.Apply(ReadMargins(ChildOf(Table.Properties, 'w:tblCellMar')));
  if Cell <> nil then
    Result.Apply(ReadMargins(ChildOf(Cell.Properties, 'w:tcMar')));
end;

function CellFillOf(Theme: TWordTheme; Table: TWordTable; Cell: TWordCell): string;
var
  Part: TWordTablePart;
begin
  Result := Theme.Fill(ChildOf(Cell.Properties, 'w:shd'));
  if (Result <> '') or (Table.Style = nil) then Exit;
  for Part := High(TWordTablePart) downto wtpBand1Vert do
    if (Part in Cell.Parts) and (Table.Style.Parts[Part].Fill <> '') then
      Exit(Table.Style.Parts[Part].Fill);
  Result := Theme.Fill(ChildOf(Table.Properties, 'w:shd'));
  if Result = '' then
    Result := Table.Style.Parts[wtpWhole].Fill;
end;

function CellBorderOf(Theme: TWordTheme; Table: TWordTable; Cell: TWordCell;
  Side: TWordSide): TWordBorder;
var
  Borders: TWordBorders;
  Part: TWordTablePart;
  AtEdge: Boolean;

  function Outside(Part: TWordTablePart): Boolean;
  begin
    case Side of
      wsTop: Result := (Cell.Row = 0) or (Part in [wtpBand1Horz, wtpBand2Horz, wtpLastRow,
        wtpFirstRow, wtpSeCell..wtpNwCell]);
      wsBottom: Result := (Cell.Row + Max(1, Cell.RowSpan) > High(Table.Rows)) or
        (Part in [wtpBand1Horz, wtpBand2Horz, wtpLastRow, wtpFirstRow, wtpSeCell..wtpNwCell]);
      wsLeft: Result := (Cell.Col = 0) or (Part in [wtpBand1Vert, wtpBand2Vert, wtpLastCol,
        wtpFirstCol, wtpSeCell..wtpNwCell]);
    else
      Result := (Cell.Col + Cell.Span >= Table.ColCount) or (Part in [wtpBand1Vert,
        wtpBand2Vert, wtpLastCol, wtpFirstCol, wtpSeCell..wtpNwCell]);
    end;
  end;

  function Take(const Borders: TWordBorders; AtEdge: Boolean): Boolean;
  begin
    if AtEdge then
      Result := Borders[Side].IsGiven
    else if Side in [wsTop, wsBottom] then
      Result := Borders[wsInsideH].IsGiven
    else
      Result := Borders[wsInsideV].IsGiven;
    if not Result then Exit;
    if AtEdge then
      CellBorderOf := Borders[Side]
    else if Side in [wsTop, wsBottom] then
      CellBorderOf := Borders[wsInsideH]
    else
      CellBorderOf := Borders[wsInsideV];
  end;

begin
  Result := Default(TWordBorder);
  Borders := Default(TWordBorders);
  Theme.ReadBorders(ChildOf(Cell.Properties, 'w:tcBorders'), Borders);
  if Take(Borders, True) then Exit;
  if Table.Style <> nil then
    for Part := High(TWordTablePart) downto wtpBand1Vert do
      if (Part in Cell.Parts) and Take(Table.Style.Parts[Part].Borders, Outside(Part)) then Exit;
  AtEdge := Outside(wtpWhole);
  Borders := Default(TWordBorders);
  Theme.ReadBorders(ChildOf(Table.Properties, 'w:tblBorders'), Borders);
  if Take(Borders, AtEdge) then Exit;
  if Table.Style <> nil then
    Take(Table.Style.Parts[wtpWhole].Borders, AtEdge);
end;

{ A width of the file in points. IsPart says that it is a part of the room, from 0 to 1. }

end.
