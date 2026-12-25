{ The pages of a Word document: where every line, table and picture is. All lengths are in points,
  from the top left corner of the page. Rules that are not obvious are from the measurements of
  Word in packages/docx-engine/tests/fixtures/truths. }
unit Office.Word.Pages;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Vcl.Graphics, Office.Drawio.Xml, Office.Word.Types,
  Office.Word.Styles, Office.Word.Numbering, Office.Word.Content, Office.Word.Document,
  Office.Word.Lines, Office.Word.Tables;

type
  TWordItemKind = (
    wiLine,
    { A colored area }
    wiFill,
    { A line of a border. One of Width and Height is zero. }
    wiRule,
    wiDrawing,
    { The area of a cell, which is not drawn }
    wiCell);

  TWordItem = record
    Kind: TWordItemKind;
    { Of a line this is the column that it is in. }
    X, Y, Width, Height: Double;
    Story: TWordStory;
    Para, Line: Integer;
    Layout: TWordParaLayout;
    Color: TColor;
    Border: TWordBorder;
    Drawing: TWordDrawing;
    { Below the text }
    IsBehind: Boolean;
    { Above the text, as is everything that is written in it }
    IsInFront: Boolean;
    Cell: TWordCell;
  end;

  TWordItemList = class
  private
    FItems: array of TWordItem;
    FCount: Integer;
    function GetItem(Index: Integer): TWordItem;
  public
    procedure Add(const Item: TWordItem);
    { Adds items of another list, moved }
    procedure AddFrom(List: TWordItemList; First, Behind: Integer; X, Y: Double);
    procedure Truncate(NewCount: Integer);
    procedure Move(First: Integer; X, Y: Double);
    { All items from this one on are above the text. }
    procedure BringToFront(First: Integer);
    property Count: Integer read FCount;
    property Items[Index: Integer]: TWordItem read GetItem; default;
  end;

  TWordSlabNote = record
    Slab: Integer;
    Id: string;
    IsEndnote: Boolean;
    Number: Integer;
  end;

  { Text and tables one below the other, without pages. A page can only end between slabs. }
  TWordFlow = class
  public
    Items: TWordItemList;
    Slabs: array of record
      Top, Bottom: Double;
      First, Behind: Integer;
    end;
    Notes: array of TWordSlabNote;
    Height: Double;
    WidestWord, OneLine: Double;
    constructor Create;
    destructor Destroy; override;
  end;

  TWordPage = class
  private
    FOwned: TObjectList;
    FHasHead: Boolean;
  public
    Index: Integer;
    { What its number shows, and the number itself }
    Number: Integer;
    Section: Integer;
    { The first page of its section }
    IsFirst: Boolean;
    { It is only there so that the next one is on the other side. }
    IsBlank: Boolean;
    Width, Height: Double;
    BodyTop, BodyBottom, Left, Right: Double;
    { The body with its notes }
    Items: TWordItemList;
    { The paragraphs of the body on the page. FirstPara is larger when there are none. }
    FirstPara, LastPara: Integer;
    constructor Create;
    destructor Destroy; override;
  end;

  TWordCaretBox = record
    Page: Integer;
    X, Y, Height: Double;
  end;

  TWordArea = record
    X, Y, Width, Height: Double;
  end;
  TWordAreas = array of TWordArea;

  { Room for text on a page, in one column }
  TColumnState = record
    PageCount, ItemCount, Column, Note, Endnote, FloatCount, PageNotes: Integer;
    Top, Y, MaxY, LastAfter, NotesHeight: Double;
    IsAtTop: Boolean;
    LastPara: Integer;
  end;

  TPageFrame = record
    IsGiven: Boolean;
    { Where the corner of the page is }
    X, Y: Double;
    Page: TWordPage;
  end;

  TWordPages = class
  private
    FDocument: TWordDocument;
    FLiner: TWordLiner;
    FPages: TObjectList;
    FVersion: Int64;
    FOwned: TObjectList;
    FHeads: array of record
      Part: string;
      Room, Height: Double;
    end;
    { While the pages are made }
    FPage: TWordPage;
    FSections: TWordSections;
    FSection: TWordSection;
    FSectionIndex: Integer;
    FState: TColumnState;
    { Where the columns end at the most. A lower number makes them equally long. }
    FLimit: Double;
    FFloats: TWordObstacles;
    FPageNotes: array of TWordSlabNote;
    FKeepUntil: Integer;
    FEndnotes: array of TWordSlabNote;
    FNoteFlows: TStringList;
    { For the numbers in headers }
    FHeadPage: TWordPage;
    { The page as the text sees it that is laid out now. Without one, everything is counted from
      the text itself. }
    FFrame: TPageFrame;
    function GetCount: Integer;
    function GetPage(Index: Integer): TWordPage;
    function ColumnLeft(Column: Integer): Double;
    function ColumnRoom: Double;
    function Bottom: Double;
    procedure Clear;
    procedure Rewind(const State: TColumnState);
    procedure FinishPage;
    procedure NewPage(IsBlank: Boolean = False);
    procedure NextColumn(Forced: Boolean; WholePage: Boolean = False);
    procedure StartSection(Index: Integer);
    procedure PlaceSection(First, Behind: Integer);
    procedure PlaceBlock(Index, Behind: Integer);
    procedure PlacePara(Index, Behind: Integer);
    procedure PlaceTable(Index, Behind: Integer);
    procedure PlaceEndnotes;
    function KeepNeeds(Index, Behind: Integer; out Last: Integer): Double;
    function LinesNeeded(Layout: TWordParaLayout): Integer;
    function GapBetween(const Before, After: TWordParaResult; Space, Next: Double): Double;
    function PrevLook(Para: Integer; out Look: TWordParaResult): Boolean;
    function BodyContext(Note, Endnote: Integer): TWordLineContext;
    function LayBody(Para: Integer; Note, Endnote: Integer): TWordParaLayout;
    function NoteFlow(const Note: TWordSlabNote; Room: Double): TWordFlow;
    function NoteHeight(const Notes: array of TWordSlabNote): Double;
    procedure AddNotes(const Notes: array of TWordSlabNote);
    function NotesOfLines(Layout: TWordParaLayout; First, Last: Integer): TArray<TWordSlabNote>;
    { Where a drawing is that does not stand in the line. X and Y are the paragraph. }
    procedure FindDrawing(Drawing: TWordDrawing; X, Y, Room: Double; out Left, Top: Double);
    procedure EmitAnchors(List: TWordItemList; Layout: TWordParaLayout; Story: TWordStory;
      Para: Integer; X, Y, Room: Double; Shared: Boolean);
    procedure AddFloats(Layout: TWordParaLayout; X, Y, Room: Double);
    function ObstaclesAt(X, Y, Height, Room: Double): TWordObstacles;
    procedure EmitDrawing(List: TWordItemList; Drawing: TWordDrawing; X, Y: Double;
      Story: TWordStory; Para: Integer; Shared: Boolean);
    procedure EmitPara(List: TWordItemList; Story: TWordStory; Para: Integer;
      Layout: TWordParaLayout; First, Last: Integer; X, Y, Room: Double; Shared: Boolean);
    function NumberText(Page: TWordPage): string;
    function FieldText(const Name: string): string;
    procedure MakeHead(Page: TWordPage);
    function HeadHeight(const Part: string; IsHeader: Boolean; Room: Double): Double;
  public
    constructor Create(ADocument: TWordDocument);
    destructor Destroy; override;
    { Makes the pages anew when the document has changed. Returns whether it did. }
    function Update: Boolean;
    procedure Invalidate;
    { The header and the footer of a page }
    function HeadItems(Page: Integer): TWordItemList;
    { Which of the headers a page shows }
    function HeaderKind(Page: TWordPage): TWordHeaderKind;
    { The part with the header or the footer of a page. Empty when it has none. }
    function HeadPart(Page: TWordPage; IsHeader: Boolean): string;
    { Shared is False for text that is on more than one page. }
    function FlowOf(Story: TWordStory; const Blocks: TWordBlocks; Room: Double;
      Shared: Boolean; NoteNumber: Integer; Owner: TObjectList): TWordFlow;
    { Near is the page to look at first, for headers and rows that are repeated. }
    function CaretBox(Story: TWordStory; const Place: TWordPlace; Near: Integer;
      out Box: TWordCaretBox; AtEnd: Boolean = False): Boolean;
    function PlaceAt(Page: Integer; X, Y: Double; Story: TWordStory): TWordPlace;
    { The story at a point: the body, a header, a footer or a note }
    function StoryAt(Page: Integer; X, Y: Double): TWordStory;
    { The place one line above or below. X is where the caret wants to be. }
    function MoveLine(const Place: TWordPlace; Down: Boolean; X: Double; Near: Integer;
      out Target: TWordPlace): Boolean;
    { The ends of the line with the caret }
    function LineStart(const Place: TWordPlace): TWordPlace;
    function LineEnd(const Place: TWordPlace): TWordPlace;
    { What is selected on a page }
    function SelectionAreas(Page: Integer): TWordAreas;
    property Document: TWordDocument read FDocument;
    property Liner: TWordLiner read FLiner;
    property Count: Integer read GetCount;
    property Pages[Index: Integer]: TWordPage read GetPage; default;
  end;

implementation

uses
  Math;

const
  { The space between the text and its notes, with the line there }
  NoteGap = 12;
  Epsilon = 0.05;

type
  TCellBox = record
    Cell: TWordCell;
    X, Width: Double;
    Flow: TWordFlow;
    Top, Left, Bottom, Right: Double;
    Shift: Double;
    Fill: TColor;
    Borders: array[wsTop..wsRight] of TWordBorder;
  end;

  TRowBox = record
    Cells: array of TCellBox;
    Height, LineAbove: Double;
    CanSplit, IsHeader, IsExact, KeepNext: Boolean;
  end;

  TTableBox = class
  public
    Table: TWordTable;
    Story: TWordStory;
    X, Width: Double;
    Rows: array of TRowBox;
    { The left edges of the columns, and the right one of the last }
    Edges: array of Double;
    function Height: Double;
    { How far below the row a cell goes }
    function CellHeight(Row: Integer; const Cell: TCellBox): Double;
    procedure Emit(List: TWordItemList; Row: Integer; X, Y, RowHeight: Double;
      const First, Behind: array of Integer; IsWhole, IsFirst, IsLast: Boolean);
    { The lines below a row that is the last one on its page. Y is the end of the row. }
    procedure EmitEnd(List: TWordItemList; Row: Integer; X, Y: Double);
    function RowEnds(Row: Integer): TArray<Integer>;
    function RowStarts(Row: Integer): TArray<Integer>;
  end;

  TTableMaker = class
  public
    Pages: TWordPages;
    Story: TWordStory;
    Table: TWordTable;
    Room: Double;
    Shared: Boolean;
    NoteNumber: Integer;
    Owner: TObjectList;
    Box: TTableBox;
    function Theme: TWordTheme;
    function WidthOfText(const Name: string; Node: TXmlNode; out IsPart: Boolean): Double;
    procedure MeasureColumns;
    procedure PlaceColumns;
    procedure MakeRow(Index: Integer);
    procedure SizeRows;
    function MarginsOf(Cell: TWordCell): TWordMargins;
    function FillOf(Cell: TWordCell): TColor;
    function BorderOf(Cell: TWordCell; Side: TWordSide): TWordBorder;
    function Make: TTableBox;
  end;

function TwipsToPoints(Twips: Integer): Double; inline;
begin
  Result := Twips / 20;
end;

{ TWordItemList }

function TWordItemList.GetItem(Index: Integer): TWordItem;
begin
  Result := FItems[Index];
end;

procedure TWordItemList.Add(const Item: TWordItem);
begin
  if FCount = Length(FItems) then
    SetLength(FItems, FCount * 2 + 16);
  FItems[FCount] := Item;
  Inc(FCount);
end;

procedure TWordItemList.AddFrom(List: TWordItemList; First, Behind: Integer; X, Y: Double);
var
  I: Integer;
begin
  for I := First to Behind - 1 do
  begin
    Add(List.FItems[I]);
    FItems[FCount - 1].X := FItems[FCount - 1].X + X;
    FItems[FCount - 1].Y := FItems[FCount - 1].Y + Y;
  end;
end;

procedure TWordItemList.Truncate(NewCount: Integer);
begin
  FCount := Min(FCount, NewCount);
end;

procedure TWordItemList.BringToFront(First: Integer);
var
  I: Integer;
begin
  for I := First to FCount - 1 do
    FItems[I].IsInFront := True;
end;

procedure TWordItemList.Move(First: Integer; X, Y: Double);
var
  I: Integer;
begin
  for I := First to FCount - 1 do
  begin
    FItems[I].X := FItems[I].X + X;
    FItems[I].Y := FItems[I].Y + Y;
  end;
end;

{ TWordFlow, TWordPage }

constructor TWordFlow.Create;
begin
  inherited Create;
  Items := TWordItemList.Create;
end;

destructor TWordFlow.Destroy;
begin
  Items.Free;
  inherited;
end;

constructor TWordPage.Create;
begin
  inherited Create;
  Items := TWordItemList.Create;
  FirstPara := MaxInt;
  LastPara := -1;
end;

destructor TWordPage.Destroy;
begin
  Items.Free;
  FOwned.Free;
  inherited;
end;

function MakeItem(Kind: TWordItemKind; X, Y, Width, Height: Double): TWordItem;
begin
  Result := Default(TWordItem);
  Result.Kind := Kind;
  Result.X := X;
  Result.Y := Y;
  Result.Width := Width;
  Result.Height := Height;
  Result.Para := -1;
end;

procedure AddRule(List: TWordItemList; const Border: TWordBorder; X, Y, Width, Height: Double);
var
  Item: TWordItem;
begin
  if not Border.IsDrawn then Exit;
  Item := MakeItem(wiRule, X, Y, Width, Height);
  Item.Border := Border;
  List.Add(Item);
end;

function SameBorder(const A, B: TWordBorder): Boolean;
begin
  Result := (A.Style = B.Style) and (A.Width = B.Width) and (A.Color = B.Color) and
    (A.Space = B.Space);
end;

{ Paragraphs that have the same lines around them are in one frame. }
function SameFrame(const A, B: TWordParaLook): Boolean;
var
  Side: TWordSide;
begin
  Result := (A.Left = B.Left) and (A.Right = B.Right);
  for Side := wsTop to wsRight do
    Result := Result and SameBorder(A.Borders[Side], B.Borders[Side]);
end;

function HasFrame(const Look: TWordParaLook): Boolean;
var
  Side: TWordSide;
begin
  Result := False;
  for Side := wsTop to wsRight do
    Result := Result or Look.Borders[Side].IsDrawn;
end;

{ TTableBox }

function TTableBox.Height: Double;
var
  I: Integer;
begin
  Result := 0;
  for I := 0 to High(Rows) do
    Result := Result + Rows[I].Height;
end;

function TTableBox.CellHeight(Row: Integer; const Cell: TCellBox): Double;
var
  I: Integer;
begin
  Result := 0;
  for I := Row to Min(High(Rows), Row + Max(1, Cell.Cell.RowSpan) - 1) do
    Result := Result + Rows[I].Height;
end;

function TTableBox.RowStarts(Row: Integer): TArray<Integer>;
begin
  Result := nil;
  SetLength(Result, Length(Rows[Row].Cells));
end;

function TTableBox.RowEnds(Row: Integer): TArray<Integer>;
var
  I: Integer;
begin
  Result := nil;
  SetLength(Result, Length(Rows[Row].Cells));
  for I := 0 to High(Result) do
    if Rows[Row].Cells[I].Flow <> nil then
      Result[I] := Length(Rows[Row].Cells[I].Flow.Slabs);
end;

{ Of two lines at the same place the thicker one is seen, and of equal ones the darker one. }
function Stronger(const A, B: TWordBorder): TWordBorder;
begin
  if not B.IsDrawn then
    Exit(A);
  if not A.IsDrawn or (B.Width > A.Width) then
    Exit(B);
  Result := A;
end;

{ Draws a part of a row. First and Behind say which slabs of every cell. IsWhole is False when
  the row goes on elsewhere, IsFirst and IsLast say that it is at the top or the bottom of what
  is seen of the table. }
procedure TTableBox.Emit(List: TWordItemList; Row: Integer; X, Y, RowHeight: Double;
  const First, Behind: array of Integer; IsWhole, IsFirst, IsLast: Boolean);
var
  I, Col, Last: Integer;
  Cell: TCellBox;
  Item: TWordItem;
  Other: TWordCell;
  Shift, Full: Double;
  Border: TWordBorder;

  function BoxOf(Cell: TWordCell): TCellBox;
  var
    Each: TCellBox;
  begin
    for Each in Rows[Cell.Row].Cells do
      if Each.Cell = Cell then
        Exit(Each);
    Result := Default(TCellBox);
  end;

begin
  for Cell in Rows[Row].Cells do
  begin
    if Cell.Fill <> clNone then
    begin
      Item := MakeItem(wiFill, X + Cell.X, Y, Cell.Width, RowHeight);
      Item.Color := Cell.Fill;
      List.Add(Item);
    end;
  end;
  for I := 0 to High(Rows[Row].Cells) do
  begin
    Cell := Rows[Row].Cells[I];
    if Cell.Flow = nil then Continue;
    Full := RowHeight;
    if IsWhole then
      Full := CellHeight(Row, Cell);
    Item := MakeItem(wiCell, X + Cell.X, Y, Cell.Width, Full);
    Item.Story := Story;
    Item.Cell := Cell.Cell;
    List.Add(Item);
    if First[I] >= Behind[I] then Continue;
    Shift := Y + Rows[Row].LineAbove + Cell.Top;
    if First[I] > 0 then
      Shift := Shift - Cell.Flow.Slabs[First[I]].Top
    else if IsWhole then
      Shift := Shift + Cell.Shift;
    List.AddFrom(Cell.Flow.Items, Cell.Flow.Slabs[First[I]].First,
      Cell.Flow.Slabs[Behind[I] - 1].Behind, X + Cell.X + Cell.Left, Shift);
  end;
  { The lines between the cells }
  for Cell in Rows[Row].Cells do
  begin
    Last := Cell.Cell.Col + Cell.Cell.Span - 1;
    if (Cell.Cell.RowSpan > 0) or IsFirst then
    begin
      Col := Cell.Cell.Col;
      while Col <= Last do
      begin
        Border := Cell.Borders[wsTop];
        Other := nil;
        if (Row > 0) and not IsFirst then
          Other := Table.CellAt(Row - 1, Col);
        if Other <> nil then
        begin
          Border := Stronger(Border, BoxOf(Other).Borders[wsBottom]);
          I := Min(Last, Other.Col + Other.Span - 1);
        end
        else
          I := Last;
        AddRule(List, Border, X + Edges[Col], Y, Edges[I + 1] - Edges[Col], 0);
        Col := I + 1;
      end;
    end;
    Border := Cell.Borders[wsLeft];
    Other := Table.CellAt(Row, Cell.Cell.Col - 1);
    if Other <> nil then
      Border := Stronger(Border, BoxOf(Other).Borders[wsRight]);
    AddRule(List, Border, X + Cell.X, Y, 0, RowHeight);
    if Table.CellAt(Row, Last + 1) = nil then
      AddRule(List, Cell.Borders[wsRight], X + Cell.X + Cell.Width, Y, 0, RowHeight);
    if IsLast or (Row = High(Rows)) or (Table.CellAt(Row + 1, Cell.Cell.Col) = nil) then
      AddRule(List, Cell.Borders[wsBottom], X + Cell.X, Y + RowHeight, Cell.Width, 0);
  end;
end;

procedure TTableBox.EmitEnd(List: TWordItemList; Row: Integer; X, Y: Double);
var
  Cell: TCellBox;
begin
  for Cell in Rows[Row].Cells do
    if Table.CellAt(Row + 1, Cell.Cell.Col) <> nil then
      AddRule(List, Cell.Borders[wsBottom], X + Cell.X, Y, Cell.Width, 0);
end;

{ TTableMaker }

function TTableMaker.Theme: TWordTheme;
begin
  Result := Pages.Document.Styles.Theme;
end;

function TTableMaker.MarginsOf(Cell: TWordCell): TWordMargins;
begin
  Result := CellMarginsOf(Table, Cell);
end;

function TTableMaker.FillOf(Cell: TWordCell): TColor;
begin
  Result := WordColor(CellFillOf(Theme, Table, Cell), clNone);
end;

function TTableMaker.BorderOf(Cell: TWordCell; Side: TWordSide): TWordBorder;
begin
  Result := CellBorderOf(Theme, Table, Cell, Side);
end;

function TTableMaker.WidthOfText(const Name: string; Node: TXmlNode;
  out IsPart: Boolean): Double;
var
  Text, Kind: string;
begin
  IsPart := False;
  Node := ChildOf(Node, Name);
  if Node = nil then
    Exit(0);
  Text := Node.Attribute('w:w');
  Kind := Node.Attribute('w:type', 'dxa');
  if Pos('%', Text) > 0 then
  begin
    IsPart := True;
    Exit(WholeOf(Text, 0) / 100);
  end;
  Result := WholeOf(Text, 0);
  if Kind = 'pct' then
  begin
    IsPart := True;
    Result := Result / 5000;
  end
  else if Kind = 'dxa' then
    Result := Result / 20
  else
    Result := 0;
end;

procedure TTableMaker.MeasureColumns;
var
  Widths, Wanted: array of Double;
  I, J, Count: Integer;
  Total, WantedTotal, Given, Extra, Value: Double;
  Row: TWordRow;
  Cell: TWordCell;
  IsPart, HasAll, IsFixed, Even: Boolean;
  Narrow, Wide: array of Double;
  Flow: TWordFlow;
  Margins: TWordMargins;
  Sum, Rest: Double;
begin
  Count := Table.ColCount;
  SetLength(Widths, Count);
  SetLength(Wanted, Count);
  Total := 0;
  Even := True;
  for I := 0 to Count - 1 do
  begin
    if I <= High(Table.Grid) then
      Widths[I] := Table.Grid[I] / 20;
    Total := Total + Widths[I];
    Even := Even and (Abs(Widths[I] - Widths[0]) < 1);
  end;
  Given := WidthOfText('w:tblW', Table.Properties, IsPart);
  if IsPart then
    Given := Given * (Room + Ord(Pages.Document.Compat < 15) * (MarginsOf(nil).Left +
      MarginsOf(nil).Right) / 20);
  IsFixed := (ChildOf(Table.Properties, 'w:tblLayout') <> nil) and
    (Table.Properties.Child('w:tblLayout').Attribute('w:type') = 'fixed');
  { What the cells say }
  for Row in Table.Rows do
    for Cell in Row.Cells do
      if Cell.Span = 1 then
      begin
        Value := WidthOfText('w:tcW', Cell.Properties, IsPart);
        if IsPart then
          Value := Value * IfThen(Given > 0, Given, Room);
        Wanted[Cell.Col] := Max(Wanted[Cell.Col], Value);
      end;
  HasAll := Count > 0;
  WantedTotal := 0;
  for I := 0 to Count - 1 do
  begin
    HasAll := HasAll and (Wanted[I] > 0);
    WantedTotal := WantedTotal + Wanted[I];
  end;
  { A grid of equal or missing columns only holds the place for the widths of the cells. }
  if HasAll and not IsFixed and (Even or (Total <= 0)) and
    (Abs(WantedTotal - Total) > Count) then
  begin
    for I := 0 to Count - 1 do
      Widths[I] := Wanted[I];
    Total := WantedTotal;
  end;
  HasAll := Total > 0;
  for I := 0 to Count - 1 do
    HasAll := HasAll and (Widths[I] > 0);
  if not HasAll and (Count > 0) then
  begin
    { Nothing is said, so the text decides: every column gets its longest word, and what is left
      by the length of its text. }
    SetLength(Narrow, Count);
    SetLength(Wide, Count);
    for Row in Table.Rows do
      for Cell in Row.Cells do
        if (Cell.Span = 1) and (Cell.RowSpan > 0) then
        begin
          Margins := MarginsOf(Cell);
          Flow := Pages.FlowOf(Story, Cell.Blocks, 100000, False, NoteNumber, Owner);
          Extra := (Margins.Left + Margins.Right) / 20;
          Narrow[Cell.Col] := Max(Narrow[Cell.Col], Flow.WidestWord + Extra);
          Wide[Cell.Col] := Max(Wide[Cell.Col], Flow.OneLine + Extra + 0.5);
        end;
    Sum := 0;
    Rest := 0;
    for I := 0 to Count - 1 do
    begin
      Narrow[I] := Max(Narrow[I], Max(12, Widths[I]));
      Wide[I] := Max(Wide[I], Narrow[I]);
      Sum := Sum + Narrow[I];
      Rest := Rest + Wide[I] - Narrow[I];
    end;
    Extra := IfThen(Given > 0, Given, Room) - Sum;
    if (Given <= 0) and (Extra > Rest) then
      Extra := Rest;
    Total := 0;
    for J := 0 to Count - 1 do
    begin
      Widths[J] := Narrow[J];
      if Extra > 0 then
        if Rest > 0 then
          Widths[J] := Widths[J] + Extra * (Wide[J] - Narrow[J]) / Rest
        else
          Widths[J] := Widths[J] + Extra / Count;
      Total := Total + Widths[J];
    end;
  end;
  { The table fills its width, or the room when it says nothing. }
  WantedTotal := Total;
  if not IsFixed then
    if Given > 0 then
      WantedTotal := Given
    else if Total > Room + 12 then
      WantedTotal := Room;
  if (Total > 0) and (Abs(WantedTotal - Total) > 1) then
    for I := 0 to Count - 1 do
      Widths[I] := Widths[I] * WantedTotal / Total;
  SetLength(Box.Edges, Count + 1);
  Box.Edges[0] := 0;
  for I := 0 to Count - 1 do
    Box.Edges[I + 1] := Box.Edges[I] + Widths[I];
  Box.Width := Box.Edges[Count];
end;

procedure TTableMaker.PlaceColumns;
var
  Align: string;
  Indent: Double;
  IsPart: Boolean;
begin
  Align := ValOf(Table.Properties, 'w:jc');
  if Align = 'center' then
    Box.X := (Room - Box.Width) / 2
  else if (Align = 'right') or (Align = 'end') then
    Box.X := Room - Box.Width
  else
  begin
    Indent := WidthOfText('w:tblInd', Table.Properties, IsPart);
    Box.X := Indent;
    { Older versions line up the text, newer ones the table. }
    if (Pages.Document.Compat < 15) and (Table.Outer = nil) then
      Box.X := Indent - MarginsOf(nil).Left / 20;
  end;
end;

procedure TTableMaker.MakeRow(Index: Integer);
var
  I, J: Integer;
  Frame: TPageFrame;
  Row: TWordRow;
  Cell: TWordCell;
  Made: TCellBox;
  Margins: TWordMargins;
  Side: TWordSide;
  Height: TXmlNode;
  Value: Boolean;
  Look: TWordParaResult;
begin
  Frame := Pages.FFrame;
  Pages.FFrame.IsGiven := False;
  Row := Table.Rows[Index];
  SetLength(Box.Rows[Index].Cells, Length(Row.Cells));
  Box.Rows[Index].IsHeader := Row.IsHeader;
  Box.Rows[Index].CanSplit := not (SwitchOf(Row.Properties, 'w:cantSplit', Value) and Value);
  Height := ChildOf(Row.Properties, 'w:trHeight');
  Box.Rows[Index].IsExact := (Height <> nil) and (Height.Attribute('w:hRule') = 'exact');
  for I := 0 to High(Row.Cells) do
  begin
    Cell := Row.Cells[I];
    Made := Default(TCellBox);
    Made.Cell := Cell;
    Made.X := Box.Edges[Min(Cell.Col, High(Box.Edges))];
    Made.Width := Box.Edges[Min(Cell.Col + Cell.Span, High(Box.Edges))] - Made.X;
    Margins := MarginsOf(Cell);
    Made.Top := Margins.Top / 20;
    Made.Left := Margins.Left / 20;
    Made.Bottom := Margins.Bottom / 20;
    Made.Right := Margins.Right / 20;
    for Side := wsTop to wsRight do
      Made.Borders[Side] := BorderOf(Cell, Side);
    if Cell.RowSpan = 0 then
    begin
      { The cell above gives it its color. }
      Made.Fill := clNone;
      for J := Index - 1 downto 0 do
        if (Table.CellAt(J, Cell.Col) <> nil) and (Table.CellAt(J, Cell.Col).RowSpan > 0) then
        begin
          Made.Fill := FillOf(Table.CellAt(J, Cell.Col));
          Break;
        end;
    end
    else
    begin
      Made.Fill := FillOf(Cell);
      Made.Flow := Pages.FlowOf(Story, Cell.Blocks, Max(6, Made.Width - Made.Left -
        Made.Right), Shared, NoteNumber, Owner);
      Box.Rows[Index].LineAbove := Max(Box.Rows[Index].LineAbove,
        Made.Borders[wsTop].Width * Ord(Made.Borders[wsTop].IsDrawn));
      if (I = 0) and (Cell.FirstPara >= 0) then
      begin
        Look := Pages.Document.ParaLook(Story, Cell.FirstPara);
        Box.Rows[Index].KeepNext := wpKeepNext in Look.Look.IsOn;
      end;
    end;
    Box.Rows[Index].Cells[I] := Made;
  end;
  Pages.FFrame := Frame;
end;

procedure TTableMaker.SizeRows;
var
  I, J, K, Last: Integer;
  Cell: TCellBox;
  Wanted, Has, Rule, Margin: Double;
  Align: string;
begin
  for I := 0 to High(Box.Rows) do
  begin
    Rule := WholeOf(ValOf(Table.Rows[I].Properties, 'w:trHeight'), 0) / 20;
    Wanted := 0;
    Margin := 0;
    for Cell in Box.Rows[I].Cells do
    begin
      Margin := Max(Margin, Cell.Bottom);
      if (Cell.Flow <> nil) and (Cell.Cell.RowSpan = 1) then
        Wanted := Max(Wanted, Max(Cell.Flow.Height, Rule) + Cell.Top + Cell.Bottom);
    end;
    if Box.Rows[I].IsExact and (Rule > 0) then
    begin
      Box.Rows[I].Height := Rule + Margin;
      Box.Rows[I].LineAbove := 0;
    end
    else
      Box.Rows[I].Height := Max(Max(Wanted, Rule), 1) + Box.Rows[I].LineAbove;
  end;
  { Cells that go over rows make the last one of them higher. }
  for I := 0 to High(Box.Rows) do
    for Cell in Box.Rows[I].Cells do
      if (Cell.Flow <> nil) and (Cell.Cell.RowSpan > 1) then
      begin
        Has := Box.CellHeight(I, Cell);
        Last := Min(High(Box.Rows), I + Cell.Cell.RowSpan - 1);
        Wanted := Cell.Flow.Height + Cell.Top + Cell.Bottom + Box.Rows[I].LineAbove;
        if (Wanted > Has) and not Box.Rows[Last].IsExact then
          Box.Rows[Last].Height := Box.Rows[Last].Height + Wanted - Has;
      end;
  for I := 0 to High(Box.Rows) do
    for J := 0 to High(Box.Rows[I].Cells) do
    begin
      Cell := Box.Rows[I].Cells[J];
      if Cell.Flow = nil then Continue;
      Align := ValOf(Cell.Cell.Properties, 'w:vAlign');
      Has := Box.CellHeight(I, Cell) - Box.Rows[I].LineAbove - Cell.Top - Cell.Bottom -
        Cell.Flow.Height;
      if Has <= 0 then Continue;
      K := J;
      if Align = 'center' then
        Box.Rows[I].Cells[K].Shift := Has / 2
      else if Align = 'bottom' then
        Box.Rows[I].Cells[K].Shift := Has;
    end;
end;

function TTableMaker.Make: TTableBox;
var
  I: Integer;
begin
  Box := TTableBox.Create;
  Owner.Add(Box);
  Box.Table := Table;
  Box.Story := Story;
  MeasureColumns;
  PlaceColumns;
  SetLength(Box.Rows, Length(Table.Rows));
  for I := 0 to High(Table.Rows) do
    MakeRow(I);
  SizeRows;
  Result := Box;
end;

{ TWordPages }

constructor TWordPages.Create(ADocument: TWordDocument);
begin
  inherited Create;
  FDocument := ADocument;
  FLiner := TWordLiner.Create(ADocument);
  FPages := TObjectList.Create(True);
  FOwned := TObjectList.Create(True);
  FNoteFlows := TStringList.Create;
  FVersion := -1;
end;

destructor TWordPages.Destroy;
begin
  FPages.Free;
  FOwned.Free;
  FNoteFlows.Free;
  FLiner.Free;
  inherited;
end;

procedure TWordPages.Clear;
begin
  FPages.Clear;
  FOwned.Clear;
  FNoteFlows.Clear;
  FHeads := nil;
  FFloats := nil;
  FPageNotes := nil;
  FEndnotes := nil;
  FKeepUntil := -1;
  FPage := nil;
end;

procedure TWordPages.Invalidate;
begin
  FVersion := -1;
end;

function TWordPages.GetCount: Integer;
begin
  Result := FPages.Count;
end;

function TWordPages.GetPage(Index: Integer): TWordPage;
begin
  Result := TWordPage(FPages[Index]);
end;

function TWordPages.NumberText(Page: TWordPage): string;
var
  Format: string;
begin
  Format := FSections[Page.Section].PageFormat;
  if Format = '' then
    Format := 'decimal';
  Result := FormatWordNumber(Page.Number, Format);
end;

function TWordPages.FieldText(const Name: string): string;
var
  I, Total: Integer;
begin
  Result := '';
  if FHeadPage = nil then Exit;
  if Name = 'PAGE' then
    Result := NumberText(FHeadPage)
  else if Name = 'NUMPAGES' then
    Result := IntToStr(Count)
  else if Name = 'SECTIONPAGES' then
  begin
    Total := 0;
    for I := 0 to Count - 1 do
      if Pages[I].Section = FHeadPage.Section then
        Inc(Total);
    Result := IntToStr(Total);
  end;
end;

{ How far apart two paragraphs are. Space is what the first one wants behind it, and Next what
  the second one wants before it. }
function TWordPages.GapBetween(const Before, After: TWordParaResult; Space, Next: Double): Double;
begin
  if (Before.Style = After.Style) then
  begin
    if wpContextual in Before.Look.IsOn then
      Space := 0;
    if wpContextual in After.Look.IsOn then
      Next := 0;
  end;
  { Between the items of a list the automatic space is left out. }
  if (Before.NumId <> '') and (After.NumId <> '') then
  begin
    if wpAfterAuto in Before.Look.IsOn then
      Space := 0;
    if wpBeforeAuto in After.Look.IsOn then
      Next := 0;
  end;
  if FDocument.AddsSpaces then
    Result := Space + Next
  else
    Result := Max(Space, Next);
end;

procedure TWordPages.EmitDrawing(List: TWordItemList; Drawing: TWordDrawing; X, Y: Double;
  Story: TWordStory; Para: Integer; Shared: Boolean);
var
  Item: TWordItem;
  Shape: TWordShape;
  Flow: TWordFlow;
  Inner: TWordStory;
  I, Start: Integer;
  Shift, Free: Double;
  Frame: TPageFrame;
begin
  Start := List.Count;
  Item := MakeItem(wiDrawing, X, Y, Drawing.Width, Drawing.Height);
  Item.Drawing := Drawing;
  Item.Story := Story;
  Item.Para := Para;
  Item.IsBehind := Drawing.Behind and not Drawing.Inline;
  List.Add(Item);
  for I := 0 to Drawing.Count - 1 do
  begin
    Shape := Drawing[I];
    if Shape.Box = nil then Continue;
    Inner := FDocument.BoxStory(Shape.Box, Story.PartName);
    Frame := FFrame;
    FFrame.IsGiven := False;
    Flow := FlowOf(Inner, Inner.Blocks, Max(6, Shape.Width - Shape.InsetLeft -
      Shape.InsetRight), Shared, 0, FOwned);
    FFrame := Frame;
    Free := Shape.Height - Shape.InsetTop - Shape.InsetBottom - Flow.Height;
    Shift := 0;
    if Shape.Anchor = 'ctr' then
      Shift := Free / 2
    else if Shape.Anchor = 'b' then
      Shift := Free;
    List.AddFrom(Flow.Items, 0, Flow.Items.Count, X + Shape.X + Shape.InsetLeft,
      Y + Shape.Y + Shape.InsetTop + Max(0, Shift));
  end;
  if not Drawing.Inline and not Drawing.Behind then
    List.BringToFront(Start);
end;

{ Some lines of a paragraph, with what is around them. Y is the top of the first line. }
procedure TWordPages.EmitPara(List: TWordItemList; Story: TWordStory; Para: Integer;
  Layout: TWordParaLayout; First, Last: Integer; X, Y, Room: Double; Shared: Boolean);
var
  Item: TWordItem;
  Look, Other: TWordParaLook;
  I: Integer;
  Top, Finish, Left, Right: Double;
  Bit: TWordBit;
  JoinsAbove, JoinsBelow: Boolean;
begin
  Look := Layout.Look.Look;
  Top := Y;
  Finish := Y + Layout.Lines[Last].Top + Layout.Lines[Last].Height - Layout.Lines[First].Top;
  if (Look.Shading <> '') or HasFrame(Look) then
  begin
    JoinsAbove := False;
    JoinsBelow := False;
    if (Para > 0) and (Story.Paras[Para - 1].Host = Story.Paras[Para].Host) then
    begin
      Other := FDocument.ParaLook(Story, Para - 1).Look;
      ResolveCharIndents(Other, FDocument.Styles.NormalSize * 10, FDocument.Styles.NormalSize * 10);
      JoinsAbove := HasFrame(Look) and SameFrame(Look, Other);
    end;
    if (Para < Story.Count - 1) and (Story.Paras[Para + 1].Host = Story.Paras[Para].Host) then
    begin
      Other := FDocument.ParaLook(Story, Para + 1).Look;
      ResolveCharIndents(Other, FDocument.Styles.NormalSize * 10, FDocument.Styles.NormalSize * 10);
      JoinsBelow := HasFrame(Look) and SameFrame(Look, Other);
    end;
    Left := X + Layout.Left + Min(0, Look.First / 20);
    Right := X + Room - Layout.Right;
    if HasFrame(Look) then
    begin
      Left := Left - Look.Borders[wsLeft].Space;
      Right := Right + Look.Borders[wsRight].Space;
      if not JoinsAbove and (First = 0) then
        Top := Top - Look.Borders[wsTop].Space
      else if JoinsAbove and (First = 0) then
        Top := Top - Layout.Before;
      if not JoinsBelow and (Last = High(Layout.Lines)) then
        Finish := Finish + Look.Borders[wsBottom].Space;
    end;
    if Look.Shading <> '' then
    begin
      Item := MakeItem(wiFill, Left, Top, Right - Left, Finish - Top);
      Item.Color := WordColor(Look.Shading, clNone);
      if Item.Color <> clNone then
        List.Add(Item);
    end;
    AddRule(List, Look.Borders[wsLeft], Left, Top, 0, Finish - Top);
    AddRule(List, Look.Borders[wsRight], Right, Top, 0, Finish - Top);
    if (First = 0) and not JoinsAbove then
      AddRule(List, Look.Borders[wsTop], Left, Top, Right - Left, 0);
    if (Last = High(Layout.Lines)) and not JoinsBelow then
      AddRule(List, Look.Borders[wsBottom], Left, Finish, Right - Left, 0);
  end;
  for I := First to Last do
  begin
    Item := MakeItem(wiLine, X, Y + Layout.Lines[I].Top - Layout.Lines[First].Top, Room,
      Layout.Lines[I].Height);
    Item.Story := Story;
    Item.Para := Para;
    Item.Line := I;
    Item.Layout := Layout;
    List.Add(Item);
    for Bit in Layout.Lines[I].Bits do
      if Bit.Drawing <> nil then
        EmitDrawing(List, Bit.Drawing, X + Bit.X, Item.Y + Layout.Lines[I].Baseline -
          Bit.Drawing.Height, Story, Para, Shared);
  end;
end;

{ The space that the lines around a paragraph take }
procedure FrameSpace(const Look: TWordParaLook; out Above, Below: Double);
begin
  Above := 0;
  Below := 0;
  if Look.Borders[wsTop].IsDrawn then
    Above := Look.Borders[wsTop].Space + Look.Borders[wsTop].Width;
  if Look.Borders[wsBottom].IsDrawn then
    Below := Look.Borders[wsBottom].Space + Look.Borders[wsBottom].Width;
end;

function TWordPages.FlowOf(Story: TWordStory; const Blocks: TWordBlocks; Room: Double;
  Shared: Boolean; NoteNumber: Integer; Owner: TObjectList): TWordFlow;
var
  Block: TWordBlock;
  Layout: TWordParaLayout;
  Context: TWordLineContext;
  Maker: TTableMaker;
  Table: TTableBox;
  I, First: Integer;
  Y, After, Above, Below: Double;
  Last: TWordParaResult;
  HasLast: Boolean;
  Note: TWordSlabNote;

  procedure AddSlab(Top, Bottom: Double; First: Integer);
  begin
    SetLength(Result.Slabs, Length(Result.Slabs) + 1);
    Result.Slabs[High(Result.Slabs)].Top := Top;
    Result.Slabs[High(Result.Slabs)].Bottom := Bottom;
    Result.Slabs[High(Result.Slabs)].First := First;
    Result.Slabs[High(Result.Slabs)].Behind := Result.Items.Count;
  end;

begin
  Result := TWordFlow.Create;
  Owner.Add(Result);
  Y := 0;
  After := 0;
  Last := Default(TWordParaResult);
  HasLast := False;
  for Block in Blocks do
  begin
    if Block.Table <> nil then
    begin
      if Block.Table.Rows = nil then Continue;
      Maker := TTableMaker.Create;
      try
        Maker.Pages := Self;
        Maker.Story := Story;
        Maker.Table := Block.Table;
        Maker.Room := Room;
        Maker.Shared := Shared;
        Maker.NoteNumber := NoteNumber;
        Maker.Owner := Owner;
        Table := Maker.Make;
      finally
        Maker.Free;
      end;
      Y := Y + After;
      After := 0;
      HasLast := False;
      for I := 0 to High(Table.Rows) do
      begin
        First := Result.Items.Count;
        Table.Emit(Result.Items, I, Table.X, Y, Table.Rows[I].Height, Table.RowStarts(I),
          Table.RowEnds(I), True, I = 0, I = High(Table.Rows));
        AddSlab(Y, Y + Table.Rows[I].Height, First);
        Y := Y + Table.Rows[I].Height;
      end;
      Result.WidestWord := Max(Result.WidestWord, Table.Width);
      Result.OneLine := Max(Result.OneLine, Table.Width);
      Continue;
    end;
    Context := Default(TWordLineContext);
    Context.Room := Room;
    Context.NoteNumber := NoteNumber;
    Context.OnField := FieldText;
    if Story.Kind = wtBody then
    begin
      Context.Grid := FSection.Grid;
      Context.GridLetter := FSection.GridLetter;
      Context.FirstNote := FState.Note;
      Context.FirstEndnote := FState.Endnote;
    end;
    Layout := FLiner.Place(Story, Block.Para, Context, Shared);
    if not Shared then
      Owner.Add(Layout);
    if Layout.IsHidden then Continue;
    if HasLast then
      Y := Y + GapBetween(Last, Layout.Look, After, Layout.Before)
    else
      Y := Y + Layout.Before;
    FrameSpace(Layout.Look.Look, Above, Below);
    Y := Y + Above;
    for I := 0 to High(Layout.Lines) do
    begin
      First := Result.Items.Count;
      if I = 0 then
        EmitAnchors(Result.Items, Layout, Story, Block.Para, 0, Y, Room, Shared);
      EmitPara(Result.Items, Story, Block.Para, Layout, I, I, 0, Y + Layout.Lines[I].Top, Room,
        Shared);
      AddSlab(Y + Layout.Lines[I].Top, Y + Layout.Lines[I].Top + Layout.Lines[I].Height, First);
    end;
    for I := 0 to High(Layout.Notes) do
    begin
      Note.Slab := Length(Result.Slabs) - Length(Layout.Lines) + Layout.Notes[I].Line;
      Note.Id := Layout.Notes[I].Id;
      Note.IsEndnote := Layout.Notes[I].IsEndnote;
      if Note.IsEndnote then
      begin
        Note.Number := FState.Endnote;
        if Shared then
          Inc(FState.Endnote);
      end
      else
      begin
        Note.Number := FState.Note;
        if Shared then
          Inc(FState.Note);
      end;
      SetLength(Result.Notes, Length(Result.Notes) + 1);
      Result.Notes[High(Result.Notes)] := Note;
    end;
    Y := Y + Layout.Height + Below;
    After := Layout.After;
    Last := Layout.Look;
    HasLast := True;
    Result.WidestWord := Max(Result.WidestWord, Layout.WidestWord);
    Result.OneLine := Max(Result.OneLine, Layout.OneLine);
  end;
  Result.Height := Y + After;
end;

procedure TWordPages.FindDrawing(Drawing: TWordDrawing; X, Y, Room: Double;
  out Left, Top: Double);
var
  Page: TWordPage;
  First, Size: Double;
begin
  Page := FFrame.Page;
  { From left to right }
  First := X;
  Size := Room;
  if FFrame.IsGiven then
    if (Drawing.FromX = 'page') or (Drawing.FromX = 'leftMargin') then
    begin
      First := FFrame.X;
      Size := Page.Width;
      if Drawing.FromX = 'leftMargin' then
        Size := Page.Left;
    end
    else if Drawing.FromX = 'margin' then
    begin
      First := FFrame.X + Page.Left;
      Size := Page.Right - Page.Left;
    end
    else if Drawing.FromX = 'rightMargin' then
    begin
      First := FFrame.X + Page.Right;
      Size := Page.Width - Page.Right;
    end;
  if (Drawing.AlignX = 'left') or (Drawing.AlignX = 'inside') then
    Left := First
  else if Drawing.AlignX = 'center' then
    Left := First + (Size - Drawing.Width) / 2
  else if (Drawing.AlignX = 'right') or (Drawing.AlignX = 'outside') then
    Left := First + Size - Drawing.Width
  else
    Left := First + Drawing.X;
  { From top to bottom }
  First := Y;
  Size := 0;
  if FFrame.IsGiven then
    if (Drawing.FromY = 'page') or (Drawing.FromY = 'topMargin') then
    begin
      First := FFrame.Y;
      Size := Page.Height;
      if Drawing.FromY = 'topMargin' then
        Size := FSections[Page.Section].Top / 20;
    end
    else if Drawing.FromY = 'margin' then
    begin
      First := FFrame.Y + FSections[Page.Section].Top / 20;
      Size := Page.Height - (FSections[Page.Section].Top + FSections[Page.Section].Bottom) / 20;
    end
    else if Drawing.FromY = 'bottomMargin' then
    begin
      Size := FSections[Page.Section].Bottom / 20;
      First := FFrame.Y + Page.Height - Size;
    end;
  if (Drawing.AlignY = 'center') and (Size > 0) then
    Top := First + (Size - Drawing.Height) / 2
  else if ((Drawing.AlignY = 'bottom') or (Drawing.AlignY = 'outside')) and (Size > 0) then
    Top := First + Size - Drawing.Height
  else if Drawing.AlignY <> '' then
    Top := First
  else
    Top := First + Drawing.Y;
  if FFrame.IsGiven then
  begin
    { Nothing goes over the edge of the paper at the bottom. }
    if (First = Y) and (Top + Drawing.Height > FFrame.Y + Page.Height) and
      (Drawing.Height < Page.Height) then
      Top := FFrame.Y + Page.Height - Drawing.Height;
  end;
end;

procedure TWordPages.EmitAnchors(List: TWordItemList; Layout: TWordParaLayout;
  Story: TWordStory; Para: Integer; X, Y, Room: Double; Shared: Boolean);
var
  Drawing: TWordDrawing;
  Left, Top: Double;
begin
  for Drawing in Layout.Anchors do
  begin
    FindDrawing(Drawing, X, Y, Room, Left, Top);
    EmitDrawing(List, Drawing, Left, Top, Story, Para, Shared);
  end;
end;

{ The text of the page goes around these drawings. }
procedure TWordPages.AddFloats(Layout: TWordParaLayout; X, Y, Room: Double);
var
  Drawing: TWordDrawing;
  Float: TWordObstacle;
begin
  for Drawing in Layout.Anchors do
  begin
    if Drawing.Wrap = wwNone then Continue;
    FindDrawing(Drawing, X, Y, Room, Float.Left, Float.Top);
    Float.Right := Float.Left + Drawing.Width + Drawing.MarginRight;
    Float.Bottom := Float.Top + Drawing.Height + Drawing.MarginBottom;
    Float.Left := Float.Left - Drawing.MarginLeft;
    Float.Top := Float.Top - Drawing.MarginTop;
    Float.WholeWidth := Drawing.Wrap = wwTopBottom;
    SetLength(FFloats, Length(FFloats) + 1);
    FFloats[High(FFloats)] := Float;
  end;
end;

function TWordPages.ObstaclesAt(X, Y, Height, Room: Double): TWordObstacles;
var
  Float: TWordObstacle;
begin
  Result := nil;
  for Float in FFloats do
    if (Float.Bottom > Y) and (Float.Top < Y + Height) and (Float.Right > X) and
      (Float.Left < X + Room) then
    begin
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)].Left := Float.Left - X;
      Result[High(Result)].Right := Float.Right - X;
      Result[High(Result)].Top := Float.Top - Y;
      Result[High(Result)].Bottom := Float.Bottom - Y;
      Result[High(Result)].WholeWidth := Float.WholeWidth;
    end;
end;

{ Notes }

function TWordPages.NoteFlow(const Note: TWordSlabNote; Room: Double): TWordFlow;
var
  Key: string;
  Index: Integer;
  Story: TWordStory;
  Frame: TPageFrame;
begin
  Key := Note.Id + ' ' + IntToStr(Ord(Note.IsEndnote)) + ' ' + IntToStr(Round(Room * 10)) + ' ' +
    IntToStr(Note.Number);
  Index := FNoteFlows.IndexOf(Key);
  if Index >= 0 then
    Exit(TWordFlow(FNoteFlows.Objects[Index]));
  if Note.IsEndnote then
    Story := FDocument.NoteStory(wtEndnote, Note.Id)
  else
    Story := FDocument.NoteStory(wtFootnote, Note.Id);
  Result := nil;
  if Story <> nil then
  begin
    Frame := FFrame;
    FFrame.IsGiven := False;
    Result := FlowOf(Story, Story.Blocks, Room, False, Note.Number, FOwned);
    FFrame := Frame;
  end;
  FNoteFlows.AddObject(Key, Result);
end;

{ What more notes take from the page }
function TWordPages.NoteHeight(const Notes: array of TWordSlabNote): Double;
var
  I: Integer;
  Flow: TWordFlow;
begin
  Result := 0;
  for I := 0 to High(Notes) do
    if not Notes[I].IsEndnote then
    begin
      Flow := NoteFlow(Notes[I], ColumnRoom);
      if Flow <> nil then
        Result := Result + Flow.Height;
    end;
  if (Result > 0) and (FPageNotes = nil) then
    Result := Result + NoteGap;
end;

procedure TWordPages.AddNotes(const Notes: array of TWordSlabNote);
var
  I: Integer;
begin
  FState.NotesHeight := FState.NotesHeight + NoteHeight(Notes);
  for I := 0 to High(Notes) do
    if Notes[I].IsEndnote then
    begin
      SetLength(FEndnotes, Length(FEndnotes) + 1);
      FEndnotes[High(FEndnotes)] := Notes[I];
    end
    else
    begin
      SetLength(FPageNotes, Length(FPageNotes) + 1);
      FPageNotes[High(FPageNotes)] := Notes[I];
    end;
end;

function TWordPages.NotesOfLines(Layout: TWordParaLayout;
  First, Last: Integer): TArray<TWordSlabNote>;
var
  I, Note, Endnote: Integer;
  Made: TWordSlabNote;
begin
  Result := nil;
  Note := FState.Note;
  Endnote := FState.Endnote;
  for I := 0 to High(Layout.Notes) do
  begin
    Made.Slab := Layout.Notes[I].Line;
    Made.Id := Layout.Notes[I].Id;
    Made.IsEndnote := Layout.Notes[I].IsEndnote;
    if Made.IsEndnote then
    begin
      Made.Number := Endnote;
      Inc(Endnote);
    end
    else
    begin
      Made.Number := Note;
      Inc(Note);
    end;
    if (Made.Slab >= First) and (Made.Slab <= Last) then
    begin
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := Made;
    end;
  end;
end;

{ Pages and columns }

function TWordPages.ColumnLeft(Column: Integer): Double;
var
  I: Integer;
begin
  Result := FSection.Left / 20;
  for I := 0 to Column - 1 do
    Result := Result + (FSection.Columns[I] + FSection.Spaces[I]) / 20;
end;

function TWordPages.ColumnRoom: Double;
begin
  Result := FSection.Columns[FState.Column] / 20;
end;

function TWordPages.Bottom: Double;
begin
  Result := Min(FLimit, FPage.BodyBottom - FState.NotesHeight);
end;

procedure TWordPages.Rewind(const State: TColumnState);
begin
  while FPages.Count > State.PageCount do
    FPages.Delete(FPages.Count - 1);
  FPage := Pages[FPages.Count - 1];
  FPage.Items.Truncate(State.ItemCount);
  FPage.LastPara := State.LastPara;
  if FPage.LastPara < 0 then
    FPage.FirstPara := MaxInt;
  SetLength(FFloats, State.FloatCount);
  SetLength(FPageNotes, State.PageNotes);
  FState := State;
end;

{ Puts the notes at the bottom, and moves the text when it stands in the middle }
procedure TWordPages.FinishPage;
var
  I: Integer;
  Y, X, Shift: Double;
  Flow: TWordFlow;
  Item: TWordItem;
begin
  if FPage = nil then Exit;
  Shift := 0;
  if (FSection.VAlign = 'center') or (FSection.VAlign = 'bottom') then
  begin
    Shift := FPage.BodyBottom - FState.NotesHeight - Max(FState.MaxY, FState.Y);
    if FSection.VAlign = 'center' then
      Shift := Shift / 2;
    if Shift > 0 then
      FPage.Items.Move(0, 0, Shift);
  end;
  if (Length(FSection.Columns) > 1) and FSection.ColumnLine then
    for I := 1 to High(FSection.Columns) do
    begin
      Item := MakeItem(wiRule, ColumnLeft(I) - FSection.Spaces[I - 1] / 40, FState.Top, 0,
        Max(FState.MaxY, FState.Y) - FState.Top);
      Item.Border.Style := 'single';
      Item.Border.Width := 0.5;
      if Item.Height > 0 then
        FPage.Items.Add(Item);
    end;
  if FPageNotes = nil then Exit;
  X := FSection.Left / 20;
  Y := FPage.BodyBottom - FState.NotesHeight;
  Item := MakeItem(wiRule, X, Y + NoteGap / 2, 144, 0);
  Item.Border.Style := 'single';
  Item.Border.Width := 0.5;
  FPage.Items.Add(Item);
  Y := Y + NoteGap;
  for I := 0 to High(FPageNotes) do
  begin
    Flow := NoteFlow(FPageNotes[I], FSection.Columns[0] / 20);
    if Flow = nil then Continue;
    FPage.Items.AddFrom(Flow.Items, 0, Flow.Items.Count, X, Y);
    Y := Y + Flow.Height;
  end;
end;

procedure TWordPages.NewPage(IsBlank: Boolean);
var
  Made: TWordPage;
  Part: string;
begin
  FinishPage;
  Made := TWordPage.Create;
  Made.Index := FPages.Count;
  Made.Number := 1;
  if FPage <> nil then
    Made.Number := FPage.Number + 1;
  Made.IsFirst := (FPage = nil) or (FPage.Section <> FSectionIndex);
  Made.Section := FSectionIndex;
  if Made.IsFirst and (FSection.PageStart >= 0) and not IsBlank then
    Made.Number := FSection.PageStart;
  Made.IsBlank := IsBlank;
  Made.Width := FSection.Width / 20;
  Made.Height := FSection.Height / 20;
  Made.Left := FSection.Left / 20;
  Made.Right := Made.Width - FSection.Right / 20;
  Made.BodyTop := FSection.Top / 20;
  Made.BodyBottom := Made.Height - FSection.Bottom / 20;
  if not IsBlank then
  begin
    { A tall header moves the text down, and a tall footer up. }
    Part := HeadPart(Made, True);
    if (Part <> '') and not FSection.FixedTop then
      Made.BodyTop := Max(Made.BodyTop, FSection.Header / 20 + HeadHeight(Part, True,
        Made.Right - Made.Left));
    Part := HeadPart(Made, False);
    if (Part <> '') and not FSection.FixedBottom then
      Made.BodyBottom := Min(Made.BodyBottom, Made.Height - FSection.Footer / 20 -
        HeadHeight(Part, False, Made.Right - Made.Left));
    { There is always some room for the text. }
    Made.BodyTop := Min(Made.BodyTop, Made.Height * 0.6);
    Made.BodyBottom := Max(Made.BodyBottom, Made.BodyTop + 40);
  end;
  FPages.Add(Made);
  FPage := Made;
  FFloats := nil;
  FPageNotes := nil;
  FState.Column := 0;
  FState.Top := Made.BodyTop;
  FState.Y := Made.BodyTop;
  FState.MaxY := Made.BodyTop;
  FState.NotesHeight := 0;
  FState.IsAtTop := True;
  FLimit := 1E9;
  FFrame.IsGiven := True;
  FFrame.X := 0;
  FFrame.Y := 0;
  FFrame.Page := Made;
end;

{ Forced says that the document asks for it. Then the space before the text is left out. }
procedure TWordPages.NextColumn(Forced, WholePage: Boolean);
begin
  FState.MaxY := Max(FState.MaxY, FState.Y);
  if not WholePage and (FState.Column < High(FSection.Columns)) then
  begin
    Inc(FState.Column);
    FState.Y := FState.Top;
    FState.IsAtTop := True;
  end
  else
    NewPage;
  FState.LastAfter := 0;
  if Forced then
    { It is larger than any space before a paragraph. }
    FState.LastAfter := -1;
end;

function TWordPages.HeaderKind(Page: TWordPage): TWordHeaderKind;
begin
  Result := whDefault;
  if FSections[Page.Section].TitlePage and Page.IsFirst then
    Result := whFirst
  else if FDocument.EvenOdd and not Odd(Page.Number) then
    Result := whEven;
end;

function TWordPages.HeadPart(Page: TWordPage; IsHeader: Boolean): string;
begin
  if Page.IsBlank then
    Result := ''
  else if IsHeader then
    Result := FSections[Page.Section].Headers[HeaderKind(Page)]
  else
    Result := FSections[Page.Section].Footers[HeaderKind(Page)];
end;

function HeadKind(IsHeader: Boolean): TWordStoryKind;
begin
  if IsHeader then
    Result := wtHeader
  else
    Result := wtFooter;
end;

function TWordPages.HeadHeight(const Part: string; IsHeader: Boolean; Room: Double): Double;
var
  I: Integer;
  Story: TWordStory;
  Frame: TPageFrame;
  Flow: TWordFlow;
begin
  for I := 0 to High(FHeads) do
    if (FHeads[I].Part = Part) and (Abs(FHeads[I].Room - Room) < Epsilon) then
      Exit(FHeads[I].Height);
  Result := 0;
  Story := FDocument.PartStory(HeadKind(IsHeader), Part);
  if Story <> nil then
  begin
    Frame := FFrame;
    FFrame.IsGiven := False;
    Flow := FlowOf(Story, Story.Blocks, Room, False, 0, FOwned);
    FFrame := Frame;
    Result := Flow.Height;
  end;
  SetLength(FHeads, Length(FHeads) + 1);
  FHeads[High(FHeads)].Part := Part;
  FHeads[High(FHeads)].Room := Room;
  FHeads[High(FHeads)].Height := Result;
end;

procedure TWordPages.MakeHead(Page: TWordPage);
var
  IsHeader: Boolean;
  Part: string;
  Story: TWordStory;
  Flow: TWordFlow;
  Top: Double;
  List: TWordItemList;
  Section: TWordSection;
begin
  if Page.FHasHead then Exit;
  Page.FHasHead := True;
  Page.FOwned := TObjectList.Create(True);
  List := TWordItemList.Create;
  Page.FOwned.Add(List);
  Section := FSections[Page.Section];
  FHeadPage := Page;
  try
    for IsHeader in [True, False] do
    begin
      Part := HeadPart(Page, IsHeader);
      if Part = '' then Continue;
      Story := FDocument.PartStory(HeadKind(IsHeader), Part);
      if Story = nil then Continue;
      Top := Section.Header / 20;
      if not IsHeader then
        Top := Page.Height - Section.Footer / 20 - HeadHeight(Part, False, Page.Right -
          Page.Left);
      FFrame.IsGiven := True;
      FFrame.X := -Page.Left;
      FFrame.Y := -Top;
      FFrame.Page := Page;
      Flow := FlowOf(Story, Story.Blocks, Page.Right - Page.Left, False, 0, Page.FOwned);
      List.AddFrom(Flow.Items, 0, Flow.Items.Count, Page.Left, Top);
    end;
  finally
    FHeadPage := nil;
    FFrame.IsGiven := False;
  end;
end;

function TWordPages.HeadItems(Page: Integer): TWordItemList;
begin
  MakeHead(Pages[Page]);
  Result := TWordItemList(Pages[Page].FOwned[0]);
end;

{ The body }

function TWordPages.BodyContext(Note, Endnote: Integer): TWordLineContext;
begin
  Result := Default(TWordLineContext);
  Result.Room := ColumnRoom;
  Result.Grid := FSection.Grid;
  Result.GridLetter := FSection.GridLetter;
  Result.FirstNote := Note;
  Result.FirstEndnote := Endnote;
end;

function TWordPages.LayBody(Para: Integer; Note, Endnote: Integer): TWordParaLayout;
begin
  Result := FLiner.Place(FDocument.Body, Para, BodyContext(Note, Endnote));
end;

function TWordPages.PrevLook(Para: Integer; out Look: TWordParaResult): Boolean;
begin
  Result := (Para > 0) and (FDocument.Body.CellOf(Para - 1) = nil);
  if Result then
    Look := FDocument.ParaLook(FDocument.Body, Para - 1);
end;

{ How many lines must be on the page where a paragraph begins }
function TWordPages.LinesNeeded(Layout: TWordParaLayout): Integer;
begin
  Result := Length(Layout.Lines);
  if wpKeepLines in Layout.Look.Look.IsOn then Exit;
  if not (wpWidow in Layout.Look.Look.IsOn) then
    Result := Min(Result, 1)
  else if Result > 3 then
    Result := 2;
end;

{ The height of paragraphs that must stay together, from this one on, with the first lines of the
  one behind them. Last is the last one that is kept. }
function TWordPages.KeepNeeds(Index, Behind: Integer; out Last: Integer): Double;
var
  Story: TWordStory;
  Layout, Before: TWordParaLayout;
  I, Lines, Note, Endnote: Integer;
  Above, Below, After: Double;
  Table: TWordTable;
begin
  Story := FDocument.Body;
  Result := 0;
  After := 0;
  Before := nil;
  Note := FState.Note;
  Endnote := FState.Endnote;
  Last := Index;
  for I := Index to Behind - 1 do
  begin
    Table := Story.Blocks[I].Table;
    if Table <> nil then
    begin
      { The head of a table comes with its first row. That is a guess, as it is not laid out. }
      Exit(Result + After + 20 * Min(2, Length(Table.Rows)));
    end;
    Layout := LayBody(Story.Blocks[I].Para, Note, Endnote);
    Inc(Note, Length(Layout.Notes));
    if Layout.IsHidden then Continue;
    FrameSpace(Layout.Look.Look, Above, Below);
    if Before <> nil then
      Result := Result + GapBetween(Before.Look, Layout.Look, After, Layout.Before);
    if (I > Index) and (wpPageBreak in Layout.Look.Look.IsOn) then Exit;
    Result := Result + Above;
    if not (wpKeepNext in Layout.Look.Look.IsOn) then
    begin
      Lines := LinesNeeded(Layout);
      Exit(Result + Layout.Lines[Lines - 1].Top + Layout.Lines[Lines - 1].Needed);
    end;
    Result := Result + Layout.Height + Below;
    After := Layout.After;
    Before := Layout;
    Last := I;
    if Result > 5000 then Exit;
  end;
end;

procedure TWordPages.PlacePara(Index, Behind: Integer);
var
  Para, First, Last, Count, Lines, FloatCount, KeepLast: Integer;
  Layout: TWordParaLayout;
  Story: TWordStory;
  Before: TWordParaResult;
  Gap, Y, X, Room, Above, Below, Needs: Double;
  HasBefore, Forced, IsWhole: Boolean;
  Context: TWordLineContext;
  Notes: TArray<TWordSlabNote>;
  Ending: TWordLineEnd;
  { An empty paragraph that only ends its section never opens a page. }
  IsLoose: Boolean;

  function HeightTo(Line: Integer): Double;
  begin
    Result := Layout.Lines[Line].Top + Layout.Lines[Line].Height - Layout.Lines[First].Top;
  end;

  procedure FindGap;
  begin
    if FState.LastAfter < 0 then
      { After a break there is no space before the text. }
      Gap := IfThen(FDocument.Compat < 15, Layout.Before, 0)
    else if HasBefore and not FState.IsAtTop then
      Gap := GapBetween(Before, Layout.Look, FState.LastAfter, Layout.Before)
    else if FState.IsAtTop then
      { At the start of a section some of it may be left. }
      Gap := Max(0, Layout.Before - FState.LastAfter)
    else
      Gap := Layout.Before + FState.LastAfter;
  end;

begin
  Story := FDocument.Body;
  Para := Story.Blocks[Index].Para;
  Layout := LayBody(Para, FState.Note, FState.Endnote);
  if Layout.IsHidden then
  begin
    if FPage.FirstPara > Para then
      FPage.FirstPara := Para;
    FPage.LastPara := Para;
    EmitPara(FPage.Items, Story, Para, Layout, 0, 0, ColumnLeft(FState.Column), FState.Y,
      ColumnRoom, True);
    Exit;
  end;
  HasBefore := PrevLook(Para, Before);
  IsLoose := (Story.Text(Para) = '') and not FState.IsAtTop and
    (ChildOf(Story.Content(Para).PPr, 'w:sectPr') <> nil);
  if (wpPageBreak in Layout.Look.Look.IsOn) and
    not (FState.IsAtTop and (FState.Column = 0) and (FState.Top = FPage.BodyTop)) then
  begin
    NextColumn(True, True);
    Layout := LayBody(Para, FState.Note, FState.Endnote);
  end;
  FrameSpace(Layout.Look.Look, Above, Below);
  FindGap;
  if (wpKeepNext in Layout.Look.Look.IsOn) and (Index > FKeepUntil) and not FState.IsAtTop then
  begin
    Needs := KeepNeeds(Index, Behind, KeepLast);
    FKeepUntil := KeepLast;
    if (FState.Y + Gap + Needs > Bottom + Epsilon) and
      (Needs <= FPage.BodyBottom - FPage.BodyTop) then
    begin
      NextColumn(False);
      Layout := LayBody(Para, FState.Note, FState.Endnote);
      FindGap;
    end;
  end;
  First := 0;
  FloatCount := Length(FFloats);
  repeat
    X := ColumnLeft(FState.Column);
    Room := ColumnRoom;
    Y := FState.Y;
    if First = 0 then
    begin
      FindGap;
      Y := Y + Gap + Above;
      SetLength(FFloats, FloatCount);
      if Layout.Anchors <> nil then
        AddFloats(Layout, X, Y, Room);
      if FFloats <> nil then
      begin
        Context := BodyContext(FState.Note, FState.Endnote);
        Context.Obstacles := ObstaclesAt(X, Y, Max(Layout.Height, 20) * 2, Room);
        Layout := FLiner.Place(Story, Para, Context);
      end;
    end;
    Count := Length(Layout.Lines);
    { As many lines as fit }
    Last := First - 1;
    Ending := wnNone;
    while Last < Count - 1 do
    begin
      Notes := NotesOfLines(Layout, First, Last + 1);
      if Y + Layout.Lines[Last + 1].Top + Layout.Lines[Last + 1].Needed -
        Layout.Lines[First].Top > Bottom - NoteHeight(Notes) + Epsilon + Ord(IsLoose) * 1000 then
        Break;
      Inc(Last);
      Ending := Layout.Lines[Last].Ending;
      if Ending in [wnPage, wnColumn] then Break;
    end;
    IsWhole := Last = Count - 1;
    Forced := (Last >= First) and (Ending in [wnPage, wnColumn]);
    if not IsWhole and not Forced then
    begin
      Lines := Last - First + 1;
      if wpKeepLines in Layout.Look.Look.IsOn then
        Lines := 0
      else if wpWidow in Layout.Look.Look.IsOn then
      begin
        if Count - First - Lines = 1 then
          Dec(Lines);
        if (First = 0) and (Lines = 1) then
          Lines := 0;
      end;
      if Lines <= 0 then
      begin
        if not FState.IsAtTop then
        begin
          SetLength(FFloats, FloatCount);
          NextColumn(False);
          FloatCount := Length(FFloats);
          Layout := LayBody(Para, FState.Note, FState.Endnote);
          Continue;
        end;
        { It does not fit on an empty page either. }
        Lines := Max(1, Last - First + 1);
      end;
      Last := First + Lines - 1;
    end;
    if FPage.FirstPara > Para then
      FPage.FirstPara := Para;
    FPage.LastPara := Para;
    if First = 0 then
      EmitAnchors(FPage.Items, Layout, Story, Para, X, Y, Room, True);
    EmitPara(FPage.Items, Story, Para, Layout, First, Last, X, Y, Room, True);
    AddNotes(NotesOfLines(Layout, First, Last));
    FState.Y := Y + HeightTo(Last);
    FState.IsAtTop := False;
    FState.LastAfter := Layout.After;
    First := Last + 1;
    if First >= Count then
      FState.Y := FState.Y + Below;
    if Forced then
      NextColumn(True, Ending = wnPage)
    else if First < Count then
      NextColumn(False);
  until First >= Count;
  for First := 0 to High(Layout.Notes) do
    if Layout.Notes[First].IsEndnote then
      Inc(FState.Endnote)
    else
      Inc(FState.Note);
end;

procedure TWordPages.PlaceTable(Index, Behind: Integer);
var
  Maker: TTableMaker;
  Box: TTableBox;
  Story: TWordStory;
  Row, Heads, I, J, Last: Integer;
  X, Free, Used, Rest, Needs: Double;
  First, Ends: TArray<Integer>;
  IsFirst, CanSplit, HasMore, IsSplit: Boolean;
  Cell: TCellBox;
  Notes: TArray<TWordSlabNote>;
  Block: TWordBlock;

  { Goes on with the row in the next column. The head comes again there. }
  procedure GoOn(IsEnded: Boolean);
  var
    I: Integer;
  begin
    if not IsEnded and (Row > 0) and not FState.IsAtTop then
      Box.EmitEnd(FPage.Items, Row - 1, X, FState.Y);
    NextColumn(False);
    X := ColumnLeft(FState.Column) + Box.X;
    IsFirst := True;
    if Row >= Heads then
      for I := 0 to Heads - 1 do
      begin
        Box.Emit(FPage.Items, I, X, FState.Y, Box.Rows[I].Height, Box.RowStarts(I),
          Box.RowEnds(I), True, I = 0, False);
        FState.Y := FState.Y + Box.Rows[I].Height;
        IsFirst := False;
      end;
    FState.IsAtTop := True;
  end;

  { The notes of these slabs of the row }
  function RowNotes: TArray<TWordSlabNote>;
  var
    I, J: Integer;
  begin
    Result := nil;
    for I := 0 to High(Box.Rows[Row].Cells) do
      if Box.Rows[Row].Cells[I].Flow <> nil then
        for J := 0 to High(Box.Rows[Row].Cells[I].Flow.Notes) do
          if (Box.Rows[Row].Cells[I].Flow.Notes[J].Slab >= First[I]) and
            (Box.Rows[Row].Cells[I].Flow.Notes[J].Slab < Ends[I]) then
          begin
            SetLength(Result, Length(Result) + 1);
            Result[High(Result)] := Box.Rows[Row].Cells[I].Flow.Notes[J];
          end;
  end;

  procedure NotePara;
  var
    Cells: TWordRow;
  begin
    Cells := Box.Table.Rows[Row];
    if Cells.Cells = nil then Exit;
    if Cells.Cells[0].FirstPara >= 0 then
      FPage.FirstPara := Min(FPage.FirstPara, Cells.Cells[0].FirstPara);
    FPage.LastPara := Max(FPage.LastPara, Cells.Cells[High(Cells.Cells)].LastPara);
  end;

begin
  Story := FDocument.Body;
  Block := Story.Blocks[Index];
  if Block.Table.Rows = nil then Exit;
  Maker := TTableMaker.Create;
  try
    Maker.Pages := Self;
    Maker.Story := Story;
    Maker.Table := Block.Table;
    Maker.Room := ColumnRoom;
    Maker.Shared := True;
    Maker.Owner := FOwned;
    Box := Maker.Make;
  finally
    Maker.Free;
  end;
  if not FState.IsAtTop then
    FState.Y := FState.Y + Max(0, FState.LastAfter);
  FState.LastAfter := 0;
  X := ColumnLeft(FState.Column) + Box.X;
  Heads := 0;
  while (Heads < High(Box.Rows)) and Box.Rows[Heads].IsHeader do
    Inc(Heads);
  IsFirst := True;
  Row := 0;
  while Row <= High(Box.Rows) do
  begin
    First := Box.RowStarts(Row);
    Ends := Box.RowEnds(Row);
    Rest := Box.Rows[Row].Height;
    { Rows that stay together, and the head with the first row behind it }
    Last := Row;
    Needs := Rest;
    while (Last < High(Box.Rows)) and (Box.Rows[Last].KeepNext or (Row = 0) and
      (Last < Heads)) do
    begin
      Inc(Last);
      Needs := Needs + Box.Rows[Last].Height;
    end;
    if (Last > Row) and ((Row = 0) or not Box.Rows[Row - 1].KeepNext) and
      not FState.IsAtTop and (FState.Y + Needs > Bottom + Epsilon) and
      (Needs < FPage.BodyBottom - FPage.BodyTop) then
    begin
      GoOn(False);
    end;
    IsSplit := False;
    repeat
      Free := Bottom - NoteHeight(RowNotes) - FState.Y;
      if (Rest <= Free + Epsilon) or
        (Rest <= Bottom - FState.Y + Epsilon) and FState.IsAtTop then
      begin
        NotePara;
        Box.Emit(FPage.Items, Row, X, FState.Y, Rest, First, Ends, not IsSplit, IsFirst or
          IsSplit, Row = High(Box.Rows));
        AddNotes(RowNotes);
        FState.Y := FState.Y + Rest;
        FState.IsAtTop := False;
        IsFirst := False;
        Break;
      end;
      { The slabs of every cell that fit }
      CanSplit := (Box.Rows[Row].CanSplit or FState.IsAtTop) and not Box.Rows[Row].IsExact;
      HasMore := False;
      Used := 0;
      for I := 0 to High(Ends) do
      begin
        Cell := Box.Rows[Row].Cells[I];
        if Cell.Flow = nil then Continue;
        J := First[I];
        while (J <= High(Cell.Flow.Slabs)) and (Cell.Flow.Slabs[J].Bottom -
          IfThen(First[I] > 0, Cell.Flow.Slabs[First[I]].Top, 0) + Cell.Top + Cell.Bottom +
          Box.Rows[Row].LineAbove <= Free + Epsilon) do
          Inc(J);
        if (J = First[I]) and (J <= High(Cell.Flow.Slabs)) then
          CanSplit := False;
        Ends[I] := J;
        if J <= High(Cell.Flow.Slabs) then
          HasMore := True;
      end;
      if not CanSplit or not HasMore then
      begin
        Ends := Box.RowEnds(Row);
        if not FState.IsAtTop then
        begin
          GoOn(False);
          Continue;
        end;
        { Higher than a page and not to be divided }
        NotePara;
        Box.Emit(FPage.Items, Row, X, FState.Y, Rest, First, Ends, not IsSplit, IsFirst,
          Row = High(Box.Rows));
        AddNotes(RowNotes);
        FState.Y := FState.Y + Rest;
        FState.IsAtTop := False;
        IsFirst := False;
        Break;
      end;
      NotePara;
      Notes := RowNotes;
      Box.Emit(FPage.Items, Row, X, FState.Y, Free, First, Ends, False, IsFirst or IsSplit,
        True);
      AddNotes(Notes);
      FState.Y := FState.Y + Free;
      FState.IsAtTop := False;
      First := Copy(Ends);
      Ends := Box.RowEnds(Row);
      { What is left is as high as the highest rest. }
      Used := 0;
      for I := 0 to High(First) do
      begin
        Cell := Box.Rows[Row].Cells[I];
        if (Cell.Flow = nil) or (First[I] > High(Cell.Flow.Slabs)) then Continue;
        Used := Max(Used, Cell.Flow.Height - Cell.Flow.Slabs[First[I]].Top + Cell.Top +
          Cell.Bottom);
      end;
      Rest := Used + Box.Rows[Row].LineAbove;
      IsSplit := True;
      GoOn(True);
    until False;
    Inc(Row);
  end;
  FState.LastAfter := 0;
end;

procedure TWordPages.PlaceBlock(Index, Behind: Integer);
begin
  if FDocument.Body.Blocks[Index].Table <> nil then
    PlaceTable(Index, Behind)
  else
    PlacePara(Index, Behind);
end;

procedure TWordPages.StartSection(Index: Integer);
var
  Start: string;
  Excess: Double;
begin
  FSectionIndex := Index;
  FSection := FSections[Index];
  Start := FSection.Start;
  if FPage = nil then
  begin
    NewPage;
    Exit;
  end;
  if (Start = 'continuous') and (Abs(FSection.Width / 20 - FPage.Width) < 1) and
    (Abs(FSection.Height / 20 - FPage.Height) < 1) then
  begin
    { The text goes on below all of the columns. }
    FState.Y := Max(FState.MaxY, FState.Y);
    FState.MaxY := FState.Y;
    FState.Top := FState.Y;
    FState.Column := 0;
    FLimit := 1E9;
    Exit;
  end;
  Excess := FState.LastAfter;
  if (Start = 'evenPage') and not Odd(FPage.Number) then
    NewPage(True)
  else if (Start = 'oddPage') and Odd(FPage.Number) then
    NewPage(True);
  NewPage;
  { Of the space before the first text only that counts which is more than the space behind the
    text above. }
  FState.LastAfter := Max(0, Excess);
end;

{ Lays out a section, and makes its columns equally long when the text goes on below them }
procedure TWordPages.PlaceSection(First, Behind: Integer);
var
  Before: TColumnState;
  I, Round, KeepUntil: Integer;
  Highest, Lowest, Middle: Double;
  Endnotes: Integer;

  procedure PlaceAll;
  var
    I: Integer;
  begin
    for I := First to Behind - 1 do
      PlaceBlock(I, Behind);
  end;

begin
  FState.PageCount := FPages.Count;
  FState.ItemCount := FPage.Items.Count;
  FState.FloatCount := Length(FFloats);
  FState.PageNotes := Length(FPageNotes);
  FState.LastPara := FPage.LastPara;
  Before := FState;
  KeepUntil := FKeepUntil;
  Endnotes := Length(FEndnotes);
  PlaceAll;
  if (Length(FSection.Columns) < 2) or (FSectionIndex = High(FSections)) or
    (FSections[FSectionIndex + 1].Start <> 'continuous') or
    (FPages.Count > Before.PageCount) then Exit;
  Highest := Before.Y;
  Lowest := FPage.BodyBottom;
  for Round := 1 to 9 do
  begin
    Middle := (Highest + Lowest) / 2;
    Rewind(Before);
    FKeepUntil := KeepUntil;
    SetLength(FEndnotes, Endnotes);
    FLimit := Middle;
    for I := First to Behind - 1 do
    begin
      PlaceBlock(I, Behind);
      if FPages.Count > Before.PageCount then Break;
    end;
    if FPages.Count > Before.PageCount then
      Highest := Middle
    else
      Lowest := Middle;
  end;
  Rewind(Before);
  FKeepUntil := KeepUntil;
  SetLength(FEndnotes, Endnotes);
  FLimit := Lowest + 0.5;
  PlaceAll;
  FLimit := 1E9;
end;

{ The notes at the end of the document }
procedure TWordPages.PlaceEndnotes;
var
  I, J: Integer;
  Flow: TWordFlow;
  Item: TWordItem;
begin
  if FEndnotes = nil then Exit;
  FState.Y := Max(FState.Y, FState.MaxY) + Max(0, FState.LastAfter);
  if FState.Y + 40 > Bottom then
    NewPage;
  Item := MakeItem(wiRule, ColumnLeft(FState.Column), FState.Y + NoteGap / 2, 144, 0);
  Item.Border.Style := 'single';
  Item.Border.Width := 0.5;
  FPage.Items.Add(Item);
  FState.Y := FState.Y + NoteGap;
  for I := 0 to High(FEndnotes) do
  begin
    Flow := NoteFlow(FEndnotes[I], ColumnRoom);
    if Flow = nil then Continue;
    for J := 0 to High(Flow.Slabs) do
    begin
      if FState.Y + Flow.Slabs[J].Bottom - Flow.Slabs[J].Top > Bottom + Epsilon then
        NextColumn(False);
      FPage.Items.AddFrom(Flow.Items, Flow.Slabs[J].First, Flow.Slabs[J].Behind,
        ColumnLeft(FState.Column), FState.Y - Flow.Slabs[J].Top);
      FState.Y := FState.Y + Flow.Slabs[J].Bottom - Flow.Slabs[J].Top;
    end;
  end;
end;

function TWordPages.Update: Boolean;
var
  Story: TWordStory;
  Block, First, I: Integer;
begin
  Result := FVersion <> FDocument.Version;
  if not Result then Exit;
  FVersion := FDocument.Version;
  Clear;
  Story := FDocument.Body;
  FSections := FDocument.Sections;
  FState := Default(TColumnState);
  FState.Note := 1;
  FState.Endnote := 1;
  FState.LastPara := -1;
  Block := 0;
  for I := 0 to High(FSections) do
  begin
    StartSection(I);
    First := Block;
    while (Block <= High(Story.Blocks)) and ((Story.Blocks[Block].Para <=
      FSections[I].LastPara) or (I = High(FSections))) do
      Inc(Block);
    PlaceSection(First, Block);
  end;
  PlaceEndnotes;
  FinishPage;
  FPage := nil;
  FFrame.IsGiven := False;
end;

{ Places }

function IsNear(const Item: TWordItem; Story: TWordStory; Para: Integer): Boolean; inline;
begin
  Result := (Item.Kind = wiLine) and (Item.Story = Story) and (Item.Para = Para);
end;

function TWordPages.CaretBox(Story: TWordStory; const Place: TWordPlace; Near: Integer;
  out Box: TWordCaretBox; AtEnd: Boolean): Boolean;
var
  Distance, Page, Side: Integer;
  Line: TWordLine;
  Pen: TWordPen;
  Bit: TWordBit;

  function LookIn(Page: Integer): Boolean;
  var
    List: TWordItemList;
    I: Integer;
    Item: TWordItem;
  begin
    Result := False;
    if (Page < 0) or (Page >= Count) then Exit;
    if Story.Kind in [wtHeader, wtFooter] then
      List := HeadItems(Page)
    else
    begin
      if (Story.Kind = wtBody) and ((Pages[Page].FirstPara > Place.Para) or
        (Pages[Page].LastPara < Place.Para)) then Exit;
      List := Pages[Page].Items;
    end;
    for I := 0 to List.Count - 1 do
      if IsNear(List.FItems[I], Story, Place.Para) and
        (List.FItems[I].Layout.LineOf(Place.Offset, AtEnd) = List.FItems[I].Line) then
      begin
        Item := List[I];
        Line := Item.Layout.Lines[Item.Line];
        Box.Page := Page;
        Box.X := Item.X + FLiner.XOf(Item.Layout, Item.Line, Place.Offset);
        { As high as the letters around it }
        Pen := Default(TWordPen);
        if Item.Layout.Pens <> nil then
          Pen := Item.Layout.Pens[0];
        for Bit in Line.Bits do
          if (Bit.Piece >= 0) and (Bit.First <= Place.Offset) and (Bit.Drawing = nil) then
            Pen := Item.Layout.Pens[Bit.Pen];
        Box.Height := Max(4, Min(Pen.Ascent + Pen.Descent, Max(Line.Height, 4)));
        Box.Y := Item.Y + Max(0, Min(Line.Baseline - Pen.Ascent, Line.Height - Box.Height));
        Exit(True);
      end;
  end;

begin
  Result := False;
  Box := Default(TWordCaretBox);
  if (Story = nil) or (Place.Para >= Story.Count) or (Count = 0) then Exit;
  Near := EnsureRange(Near, 0, Count - 1);
  for Distance := 0 to Count - 1 do
    for Side := 0 to 1 do
    begin
      if Side = 0 then
        Page := Near + Distance
      else
        Page := Near - Distance;
      if LookIn(Page) then Exit(True);
      if Distance = 0 then Break;
    end;
end;

function TWordPages.StoryAt(Page: Integer; X, Y: Double): TWordStory;
var
  List: TWordItemList;
  I: Integer;
  Part: string;
  Shown: TWordPage;
begin
  Shown := Pages[Page];
  Result := FDocument.Body;
  { Notes are part of the page. }
  List := Shown.Items;
  for I := 0 to List.Count - 1 do
    if (List.FItems[I].Kind = wiLine) and (List.FItems[I].Story.Kind in [wtFootnote,
      wtEndnote]) and (Y >= List.FItems[I].Y) and (Y < List.FItems[I].Y +
      List.FItems[I].Height) then
      Exit(List.FItems[I].Story);
  if (Y < Shown.BodyTop) or (Y > Shown.BodyBottom) then
  begin
    Part := HeadPart(Shown, Y < Shown.BodyTop);
    if Part <> '' then
      Result := FDocument.PartStory(HeadKind(Y < Shown.BodyTop), Part);
    if Result = nil then
      Result := FDocument.Body;
  end;
end;

function TWordPages.PlaceAt(Page: Integer; X, Y: Double; Story: TWordStory): TWordPlace;
var
  List: TWordItemList;
  I, Found: Integer;
  Cell: TWordCell;
  Item: TWordItem;
  Distance, Best, DX, DY: Double;
begin
  Result := WordPlace(0, 0);
  if (Page < 0) or (Page >= Count) then Exit;
  if Story.Kind in [wtHeader, wtFooter] then
    List := HeadItems(Page)
  else
    List := Pages[Page].Items;
  { The innermost cell at the point }
  Cell := nil;
  for I := 0 to List.Count - 1 do
    if (List.FItems[I].Kind = wiCell) and (List.FItems[I].Story = Story) and
      (X >= List.FItems[I].X) and (X < List.FItems[I].X + List.FItems[I].Width) and
      (Y >= List.FItems[I].Y) and (Y < List.FItems[I].Y + List.FItems[I].Height) then
      Cell := List.FItems[I].Cell;
  Found := -1;
  Best := 1E30;
  for I := 0 to List.Count - 1 do
  begin
    if (List.FItems[I].Kind <> wiLine) or (List.FItems[I].Story <> Story) then Continue;
    if (Cell <> nil) and (Story.CellOf(List.FItems[I].Para) <> Cell) then Continue;
    DY := Max(0, Max(List.FItems[I].Y - Y, Y - List.FItems[I].Y - List.FItems[I].Height));
    DX := Max(0, Max(List.FItems[I].X - X, X - List.FItems[I].X - List.FItems[I].Width));
    Distance := DY * 100 + DX;
    if Distance < Best then
    begin
      Best := Distance;
      Found := I;
    end;
  end;
  if Found < 0 then Exit;
  Item := List[Found];
  Result.Para := Item.Para;
  Result.Offset := FLiner.OffsetAt(Item.Layout, Item.Line, X - Item.X);
end;

function TWordPages.MoveLine(const Place: TWordPlace; Down: Boolean; X: Double; Near: Integer;
  out Target: TWordPlace): Boolean;
var
  Box: TWordCaretBox;
  Page, I, Found, Step: Integer;
  List: TWordItemList;
  Item: TWordItem;
  Best, Distance, Gap, DX: Double;
  Story: TWordStory;
begin
  Result := False;
  Story := FDocument.Story;
  if not CaretBox(Story, Place, Near, Box) then Exit;
  Page := Box.Page;
  Step := -1;
  if Down then
    Step := 1;
  repeat
    if Story.Kind in [wtHeader, wtFooter] then
      List := HeadItems(Page)
    else
      List := Pages[Page].Items;
    Found := -1;
    Best := 1E30;
    for I := 0 to List.Count - 1 do
    begin
      Item := List.FItems[I];
      if (Item.Kind <> wiLine) or (Item.Story <> Story) then Continue;
      if Page <> Box.Page then
      begin
        if Down then
          Gap := Item.Y
        else
          Gap := Pages[Page].Height - Item.Y - Item.Height;
      end
      else if Down then
        Gap := Item.Y + Item.Height / 2 - Box.Y - Box.Height
      else
        Gap := Box.Y - Item.Y - Item.Height / 2;
      if Gap < 0 then Continue;
      DX := Max(0, Max(Item.X - X, X - Item.X - Item.Width));
      Distance := Gap + DX * 3;
      if Distance < Best then
      begin
        Best := Distance;
        Found := I;
      end;
    end;
    if Found >= 0 then
    begin
      Item := List[Found];
      Target.Para := Item.Para;
      Target.Offset := FLiner.OffsetAt(Item.Layout, Item.Line, X - Item.X);
      Exit(True);
    end;
    if Story.Kind <> wtBody then Exit;
    Inc(Page, Step);
  until (Page < 0) or (Page >= Count);
end;

function TWordPages.LineStart(const Place: TWordPlace): TWordPlace;
var
  Layout: TWordParaLayout;
begin
  Result := WordPlace(Place.Para, 0);
  Layout := TWordParaLayout(FDocument.Story.Content(Place.Para).Layout);
  if Layout <> nil then
    Result.Offset := Layout.Lines[Layout.LineOf(Place.Offset)].First;
end;

function TWordPages.LineEnd(const Place: TWordPlace): TWordPlace;
var
  Layout: TWordParaLayout;
  Line: Integer;
begin
  Result := WordPlace(Place.Para, Length(FDocument.Story.Text(Place.Para)));
  Layout := TWordParaLayout(FDocument.Story.Content(Place.Para).Layout);
  if Layout = nil then Exit;
  Line := Layout.LineOf(Place.Offset);
  Result.Offset := FLiner.OffsetAt(Layout, Line, 1E9);
end;

function TWordPages.SelectionAreas(Page: Integer): TWordAreas;
var
  List: TWordItemList;
  I, First, Behind: Integer;
  Item: TWordItem;
  Start, Finish: TWordPlace;
  Range: TWordCellRange;
  Line: TWordLine;
  X, Right: Double;
  Story: TWordStory;

  procedure Add(X, Y, Width, Height: Double);
  begin
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)].X := X;
    Result[High(Result)].Y := Y;
    Result[High(Result)].Width := Width;
    Result[High(Result)].Height := Height;
  end;

begin
  Result := nil;
  if not FDocument.HasSelection then Exit;
  Story := FDocument.Story;
  if Story.Kind in [wtHeader, wtFooter] then
    List := HeadItems(Page)
  else
    List := Pages[Page].Items;
  Start := FDocument.SelectionStart;
  Finish := FDocument.SelectionEnd;
  { Of more than one cell the whole cells are selected. }
  Range := Default(TWordCellRange);
  if Story.CellOf(Start.Para) <> Story.CellOf(Finish.Para) then
    Range := SelectedCells(FDocument);
  if Range.IsGiven then
  begin
    for I := 0 to List.Count - 1 do
      if (List.FItems[I].Kind = wiCell) and (List.FItems[I].Story = Story) and
        Range.Holds(List.FItems[I].Cell) then
        Add(List.FItems[I].X, List.FItems[I].Y, List.FItems[I].Width, List.FItems[I].Height);
    Exit;
  end;
  for I := 0 to List.Count - 1 do
  begin
    if (List.FItems[I].Kind <> wiLine) or (List.FItems[I].Story <> Story) or
      (List.FItems[I].Para < Start.Para) or (List.FItems[I].Para > Finish.Para) then Continue;
    Item := List[I];
    Line := Item.Layout.Lines[Item.Line];
    First := Line.First;
    Behind := Line.Behind;
    if Item.Para = Start.Para then
      First := Max(First, Start.Offset);
    if Item.Para = Finish.Para then
      Behind := Min(Behind, Finish.Offset);
    if (First > Behind) or (First = Behind) and not ((Item.Para < Finish.Para) and
      (Item.Line = High(Item.Layout.Lines))) then Continue;
    X := Item.X + FLiner.XOf(Item.Layout, Item.Line, First);
    if Behind >= Line.Behind then
      Right := Item.X + Line.Finish
    else
      Right := Item.X + FLiner.XOf(Item.Layout, Item.Line, Behind);
    { The end of a paragraph is shown as a small piece. }
    if (Item.Para < Finish.Para) and (Item.Line = High(Item.Layout.Lines)) then
      Right := Max(Right, X) + 4;
    if Right > X then
      Add(X, Item.Y, Right - X, Item.Height);
  end;
end;

end.
