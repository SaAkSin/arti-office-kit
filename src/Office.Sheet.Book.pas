{ The sheets of a workbook together, and working out their formulas.

  Only what depends on a change is worked out again. For that the book knows which formulas
  read which areas. Areas and formulas become ready one after another: an area when all of
  its cells are, and a formula when all of its areas are. What is left over at the end goes
  round in a circle. }
unit Office.Sheet.Book;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Office.Sheet.Types, Office.Sheet.Refs, Office.Sheet.Formula,
  Office.Sheet.Evaluate, Office.Sheet.Model;

type
  TBookName = record
    Name, Text: string;
    { The sheet that it holds for, or -1 }
    Sheet: Integer;
    Tree: TFormulaNode;
    Parsed: Boolean;
  end;

  TBookTable = record
    Name, Part: string;
    Sheet: Integer;
    Area: TCellArea;
    HeaderRows, TotalsRows: Integer;
    Columns: array of string;
  end;

  { An area that formulas read }
  TReadArea = record
    Sheet: Integer;
    Area: TCellArea;
    { Numbers of formulas }
    Readers: array of Integer;
    { The next one with the same hash }
    Next: Integer;
    { While working things out }
    Reached: Boolean;
    Pending: Integer;
  end;

  TFormulaState = (fsClean, fsWaiting, fsRunning, fsDone);

  TBookFormula = record
    Sheet, Row, Column: Integer;
    Tree: TFormulaNode;
    { Areas that this formula reads }
    Reads: array of Integer;
    Volatile: Boolean;
    State: TFormulaState;
    Pending: Integer;
    { Its readers know that they need not wait for it }
    Released: Boolean;
  end;

  TCellPlace = record
    Sheet, Row, Column: Integer;
  end;
  TCellPlaces = array of TCellPlace;

  TSheetBook = class(TFormulaSource)
  private
    FSheets: array of TSheet;
    FNames: array of TBookName;
    FTables: array of TBookTable;
    FFormulas: array of TBookFormula;
    FFormulaCount: Integer;
    FFreeFormulas: array of Integer;
    FAreas: array of TReadArea;
    FAreaCount: Integer;
    { Areas by hash, and larger areas by the rows that they reach }
    FHash: array of Integer;
    FBlocks: array of array of array of Integer;
    FWide: array of Integer;
    { Formulas by hash of their cell }
    FPlaces: array of Integer;
    FPlaceNext: array of Integer;
    FReady: Boolean;
    FDepth: Integer;
    FSpills: TCellPlaces;
    function GetSheet(Index: Integer): TSheet;
    function GetSheetCount: Integer;
    procedure ClearGraph;
    procedure BuildGraph;
    function AreaNumber(Sheet: Integer; const Area: TCellArea): Integer;
    procedure FindReads(Formula: Integer; Node: TFormulaNode; Sheet, Depth: Integer);
    procedure AddFormula(Sheet, Row, Column: Integer);
    procedure DropFormula(Index: Integer);
    function FormulaAt(Sheet, Row, Column: Integer): Integer;
    procedure Rehash;
    procedure CalculatePass(const Changed: TCellPlaces; const Regions: array of TReadArea;
      All: Boolean);
    procedure RunFormula(Index: Integer);
    procedure StoreResult(Index: Integer; const Value: TFormulaResult);
    procedure Spill(Index: Integer; const Value: TFormulaResult; Row, Column: Integer);
    procedure Unspill(Sheet, Row, Column: Integer; const Keep: TCellArea);
    procedure NoteSpill(Sheet, Row, Column: Integer);
  public
    destructor Destroy; override;
    { What TFormulaSource asks for }
    function SheetNumber(const Name: string): Integer; override;
    function SheetTitle(Sheet: Integer): string; override;
    function CellValue(Sheet, Row, Column: Integer): TSheetValue; override;
    function CellFormula(Sheet, Row, Column: Integer): string; override;
    function UsedArea(Sheet: Integer): TCellArea; override;
    function RowIsHidden(Sheet, Row: Integer): Boolean; override;
    function NameFormula(const Name: string; Sheet: Integer): TFormulaNode; override;
    function TableArea(const Text: string; Sheet, Row, Column: Integer; out AreaSheet: Integer;
      out Area: TCellArea): Boolean; override;

    { The book owns the sheets }
    procedure InsertSheet(Index: Integer; Sheet: TSheet);
    { The caller owns the sheet from then on }
    function ExtractSheet(Index: Integer): TSheet;
    procedure MoveSheet(From, Target: Integer);
    procedure ClearNames;
    procedure AddName(const Name, Text: string; Sheet: Integer);
    procedure ClearTables;
    procedure AddTable(const Table: TBookTable);
    { Forget which formulas read what, because cells have moved }
    procedure Invalidate;
    { A cell has another formula now, or none }
    procedure FormulaChanged(Sheet, Row, Column: Integer);
    { The array formula of this cell is about to go, with the cells that it has filled }
    procedure DropArray(Sheet, Row, Column: Integer);
    { Works out what these cells reach, and what always changes }
    procedure Calculate(const Changed: TCellPlaces);
    { The same for everything that reads a region }
    procedure CalculateRegion(Sheet: Integer; const Area: TCellArea);
    procedure CalculateAll;
    { Formulas without a result }
    procedure CalculateStale;
    property Sheets[Index: Integer]: TSheet read GetSheet; default;
    property SheetCount: Integer read GetSheetCount;
  end;

function CellPlace(Sheet, Row, Column: Integer): TCellPlace;
procedure AddPlace(var Places: TCellPlaces; Sheet, Row, Column: Integer);

implementation

uses
  Math, StrUtils, Office.Sheet.FutureFunctions, Office.Sheet.Functions,
  Office.Sheet.AreaFunctions, Office.Sheet.LookupFunctions, Office.Sheet.MoneyFunctions;

const
  { Rows are looked up in blocks of this size }
  BlockRows = 128;
  { Areas that reach more blocks stand in a list of their own }
  MostBlocks = 64;
  { How deep formulas may work out each other. Usually their order makes that needless. }
  MostDepth = 60;
  ErrSpill = '#SPILL!';

function CellPlace(Sheet, Row, Column: Integer): TCellPlace;
begin
  Result.Sheet := Sheet;
  Result.Row := Row;
  Result.Column := Column;
end;

procedure AddPlace(var Places: TCellPlaces; Sheet, Row, Column: Integer);
begin
  SetLength(Places, Length(Places) + 1);
  Places[High(Places)] := CellPlace(Sheet, Row, Column);
end;

function HashOf(Sheet, Row, Column: Integer): LongWord;
begin
  {$push}{$q-}{$r-}
  Result := LongWord(Row) * 73856093 xor LongWord(Column) * 19349663 xor LongWord(Sheet) *
    83492791;
  Result := Result xor (Result shr 15);
  {$pop}
end;

destructor TSheetBook.Destroy;
var
  I: Integer;
begin
  ClearGraph;
  ClearNames;
  for I := 0 to High(FSheets) do
    FSheets[I].Free;
  inherited;
end;

function TSheetBook.GetSheet(Index: Integer): TSheet;
begin
  Result := FSheets[Index];
end;

function TSheetBook.GetSheetCount: Integer;
begin
  Result := Length(FSheets);
end;

procedure TSheetBook.InsertSheet(Index: Integer; Sheet: TSheet);
begin
  Insert(Sheet, FSheets, Index);
  Invalidate;
end;

function TSheetBook.ExtractSheet(Index: Integer): TSheet;
begin
  Result := FSheets[Index];
  Delete(FSheets, Index, 1);
  Invalidate;
end;

procedure TSheetBook.MoveSheet(From, Target: Integer);
begin
  InsertSheet(Target, ExtractSheet(From));
end;

procedure TSheetBook.ClearNames;
var
  I: Integer;
begin
  for I := 0 to High(FNames) do
    FNames[I].Tree.Free;
  FNames := nil;
  Invalidate;
end;

procedure TSheetBook.AddName(const Name, Text: string; Sheet: Integer);
begin
  SetLength(FNames, Length(FNames) + 1);
  FNames[High(FNames)].Name := Name;
  FNames[High(FNames)].Text := Text;
  FNames[High(FNames)].Sheet := Sheet;
end;

procedure TSheetBook.ClearTables;
begin
  FTables := nil;
  Invalidate;
end;

procedure TSheetBook.AddTable(const Table: TBookTable);
begin
  SetLength(FTables, Length(FTables) + 1);
  FTables[High(FTables)] := Table;
end;

{ What formulas ask }

function TSheetBook.SheetNumber(const Name: string): Integer;
begin
  for Result := 0 to High(FSheets) do
    if SameSheetName(FSheets[Result].State.Name, Name) then
      Exit;
  Result := -1;
end;

function TSheetBook.SheetTitle(Sheet: Integer): string;
begin
  Result := FSheets[Sheet].State.Name;
end;

function TSheetBook.CellValue(Sheet, Row, Column: Integer): TSheetValue;
var
  Cell: PSheetCell;
  At: Integer;
begin
  Cell := FSheets[Sheet].Find(Row, Column);
  if Cell = nil then
    Exit(EmptyValue);
  if (Cell.Formula <> '') and (FDepth > 0) then
  begin
    { Usually it is worked out by now. OFFSET and INDIRECT read what nobody could foresee. }
    At := FormulaAt(Sheet, Row, Column);
    if (At >= 0) and (FFormulas[At].State = fsWaiting) and (FDepth < MostDepth) then
    begin
      RunFormula(At);
      Cell := FSheets[Sheet].Find(Row, Column);
    end;
  end;
  Result := Cell.Value;
end;

function TSheetBook.CellFormula(Sheet, Row, Column: Integer): string;
var
  Cell: PSheetCell;
begin
  Result := '';
  Cell := FSheets[Sheet].Find(Row, Column);
  if Cell <> nil then
    Result := Cell.Formula;
end;

function TSheetBook.UsedArea(Sheet: Integer): TCellArea;
begin
  Result := FSheets[Sheet].UsedArea;
end;

function TSheetBook.RowIsHidden(Sheet, Row: Integer): Boolean;
begin
  Result := FSheets[Sheet].RowIsHidden(Row);
end;

function TSheetBook.NameFormula(const Name: string; Sheet: Integer): TFormulaNode;
var
  I, Found: Integer;
begin
  Found := -1;
  for I := 0 to High(FNames) do
    if ((FNames[I].Sheet = Sheet) or ((FNames[I].Sheet < 0) and (Found < 0))) and
      (FoldText(FNames[I].Name) = FoldText(Name)) then
      Found := I;
  if Found < 0 then
    Exit(nil);
  if not FNames[Found].Parsed then
  begin
    FNames[Found].Parsed := True;
    try
      FNames[Found].Tree := ParseFormula(FNames[Found].Text);
    except
      on EFormulaError do
        FNames[Found].Tree := nil;
    end;
  end;
  if FNames[Found].Tree = nil then
    raise EUnknownFormula.Create(Name);
  Result := FNames[Found].Tree;
end;

{ Table1[Price], Table1[[#Headers],[Price]], [@Price] and [[#This Row],[A]:[B]] }
function TSheetBook.TableArea(const Text: string; Sheet, Row, Column: Integer;
  out AreaSheet: Integer; out Area: TCellArea): Boolean;
var
  I, At, First, Last, Count, Depth, Start: Integer;
  Name, Inner, Part: string;
  Parts: array of string;
  Headers, Data, Totals, ThisRow, Range: Boolean;

  function ColumnIndex(const Title: string): Integer;
  begin
    for Result := 0 to High(FTables[I].Columns) do
      if FoldText(FTables[I].Columns[Result]) = FoldText(Title) then
        Exit;
    Result := -1;
  end;

  { A quote takes the meaning from the next letter }
  function Plain(const Title: string): string;
  var
    K: Integer;
  begin
    Result := '';
    K := 1;
    while K <= Length(Title) do
    begin
      if (Title[K] = '''') and (K < Length(Title)) then
        Inc(K);
      Result := Result + Title[K];
      Inc(K);
    end;
  end;

begin
  Result := False;
  AreaSheet := Sheet;
  Area := CellArea(0, 0, 0, 0);
  At := Pos('[', Text);
  Name := Text;
  Inner := '';
  if At > 0 then
  begin
    Name := Copy(Text, 1, At - 1);
    Inner := Copy(Text, At + 1, Length(Text) - At - 1);
  end;
  I := 0;
  while I <= High(FTables) do
  begin
    if Name = '' then
    begin
      if (FTables[I].Sheet = Sheet) and FTables[I].Area.Contains(Row, Column) then
        Break;
    end
    else if FoldText(FTables[I].Name) = FoldText(Name) then
      Break;
    Inc(I);
  end;
  if I > High(FTables) then
    Exit;
  Headers := False;
  Data := False;
  Totals := False;
  ThisRow := False;
  Range := False;
  Parts := nil;
  Inner := Trim(Inner);
  if StartsStr('@', Inner) then
  begin
    ThisRow := True;
    Inner := Trim(Copy(Inner, 2, MaxInt));
  end;
  if (Inner <> '') and (Inner[1] <> '[') then
    Inner := '[' + Inner + ']';
  { Reads the parts in brackets, and the signs between them }
  At := 1;
  Depth := 0;
  Start := 0;
  while At <= Length(Inner) do
  begin
    case Inner[At] of
      '''':
        Inc(At);
      '[':
        begin
          Inc(Depth);
          if Depth = 1 then
            Start := At + 1;
        end;
      ']':
        begin
          Dec(Depth);
          if Depth = 0 then
          begin
            Part := Copy(Inner, Start, At - Start);
            if SameText(Part, '#All') then
            begin
              Headers := True;
              Data := True;
              Totals := True;
            end
            else if SameText(Part, '#Headers') then
              Headers := True
            else if SameText(Part, '#Data') then
              Data := True
            else if SameText(Part, '#Totals') then
              Totals := True
            else if SameText(Part, '#This Row') then
              ThisRow := True
            else
            begin
              SetLength(Parts, Length(Parts) + 1);
              Parts[High(Parts)] := Plain(Part);
            end;
          end;
        end;
      ':':
        if Depth = 0 then
          Range := True;
    end;
    Inc(At);
  end;
  Area := FTables[I].Area;
  AreaSheet := FTables[I].Sheet;
  Count := Length(Parts);
  if Count > 0 then
  begin
    First := ColumnIndex(Parts[0]);
    Last := First;
    if Range and (Count > 1) then
      Last := ColumnIndex(Parts[1]);
    if (First < 0) or (Last < 0) or ((Count > 1) and not Range) then
      Exit;
    Area.LastColumn := Area.Column + Max(First, Last);
    Area.Column := Area.Column + Min(First, Last);
  end;
  if ThisRow then
  begin
    if (AreaSheet <> Sheet) or (Row < Area.Row) or (Row > Area.LastRow) then
      Exit;
    Area.Row := Row;
    Area.LastRow := Row;
    Exit(True);
  end;
  if not Headers and not Data and not Totals then
    Data := True;
  First := Area.Row;
  Last := Area.LastRow;
  if not Headers then
    if Data then
      Inc(First, FTables[I].HeaderRows)
    else
      First := Last - FTables[I].TotalsRows + 1;
  if not Totals then
    if Data then
      Dec(Last, FTables[I].TotalsRows)
    else
      Last := First + FTables[I].HeaderRows - 1;
  Area.Row := First;
  Area.LastRow := Last;
  Result := Last >= First;
end;

{ Who reads what }

procedure TSheetBook.ClearGraph;
var
  I: Integer;
begin
  for I := 0 to FFormulaCount - 1 do
    FFormulas[I].Tree.Free;
  FFormulas := nil;
  FFormulaCount := 0;
  FFreeFormulas := nil;
  FAreas := nil;
  FAreaCount := 0;
  FHash := nil;
  FBlocks := nil;
  FWide := nil;
  FPlaces := nil;
  FPlaceNext := nil;
  FReady := False;
end;

procedure TSheetBook.Invalidate;
begin
  ClearGraph;
end;

procedure TSheetBook.Rehash;
var
  I, Size, At: Integer;
begin
  Size := 1024;
  while Size < (FFormulaCount + FAreaCount) * 2 do
    Size := Size * 2;
  SetLength(FHash, Size);
  SetLength(FPlaces, Size);
  for I := 0 to Size - 1 do
  begin
    FHash[I] := -1;
    FPlaces[I] := -1;
  end;
  for I := 0 to FAreaCount - 1 do
  begin
    At := HashOf(FAreas[I].Sheet, FAreas[I].Area.Row, FAreas[I].Area.Column) and
      LongWord(Size - 1);
    FAreas[I].Next := FHash[At];
    FHash[At] := I;
  end;
  for I := 0 to FFormulaCount - 1 do
    if FFormulas[I].Sheet >= 0 then
    begin
      At := HashOf(FFormulas[I].Sheet, FFormulas[I].Row, FFormulas[I].Column) and
        LongWord(Size - 1);
      FPlaceNext[I] := FPlaces[At];
      FPlaces[At] := I;
    end;
end;

function TSheetBook.AreaNumber(Sheet: Integer; const Area: TCellArea): Integer;
var
  At, Block, Last: Integer;
begin
  At := HashOf(Sheet, Area.Row, Area.Column) and LongWord(High(FHash));
  Result := FHash[At];
  while Result >= 0 do
  begin
    if (FAreas[Result].Sheet = Sheet) and SameArea(FAreas[Result].Area, Area) then
      Exit;
    Result := FAreas[Result].Next;
  end;
  if FAreaCount = Length(FAreas) then
    SetLength(FAreas, FAreaCount * 2 + 256);
  Result := FAreaCount;
  Inc(FAreaCount);
  FAreas[Result].Sheet := Sheet;
  FAreas[Result].Area := Area;
  FAreas[Result].Readers := nil;
  FAreas[Result].Reached := False;
  FAreas[Result].Pending := 0;
  FAreas[Result].Next := FHash[At];
  FHash[At] := Result;
  if Area.IsCell then
    Exit;
  Last := Area.LastRow div BlockRows;
  if Last - Area.Row div BlockRows >= MostBlocks then
  begin
    SetLength(FWide, Length(FWide) + 1);
    FWide[High(FWide)] := Result;
    Exit;
  end;
  if Sheet > High(FBlocks) then
    SetLength(FBlocks, Length(FSheets));
  if Last > High(FBlocks[Sheet]) then
    SetLength(FBlocks[Sheet], Last + 16);
  for Block := Area.Row div BlockRows to Last do
  begin
    SetLength(FBlocks[Sheet][Block], Length(FBlocks[Sheet][Block]) + 1);
    FBlocks[Sheet][Block][High(FBlocks[Sheet][Block])] := Result;
  end;
end;

{ Notes the areas in a formula. Names stand for formulas of their own. }
procedure TSheetBook.FindReads(Formula: Integer; Node: TFormulaNode; Sheet, Depth: Integer);

  procedure Note(AreaSheet: Integer; const Area: TCellArea);
  var
    I, Number: Integer;
  begin
    Number := AreaNumber(AreaSheet, Area);
    for I := 0 to High(FFormulas[Formula].Reads) do
      if FFormulas[Formula].Reads[I] = Number then
        Exit;
    SetLength(FFormulas[Formula].Reads, Length(FFormulas[Formula].Reads) + 1);
    FFormulas[Formula].Reads[High(FFormulas[Formula].Reads)] := Number;
    SetLength(FAreas[Number].Readers, Length(FAreas[Number].Readers) + 1);
    FAreas[Number].Readers[High(FAreas[Number].Readers)] := Formula;
  end;

var
  I, Place: Integer;
  Area: TCellArea;
  Tree: TFormulaNode;
begin
  if Depth > 20 then
    Exit;
  Place := Sheet;
  if Node.Sheet <> '' then
    Place := SheetNumber(Node.Sheet);
  case Node.Kind of
    nkArea:
      if Place >= 0 then
        Note(Place, Node.Area);
    nkTable:
      if TableArea(Node.Text, FFormulas[Formula].Sheet, FFormulas[Formula].Row,
        FFormulas[Formula].Column, Place, Area) then
        Note(Place, Area);
    nkName:
      begin
        Tree := nil;
        try
          Tree := NameFormula(Node.Text, Place);
        except
          on EUnknownFormula do;
        end;
        if Tree <> nil then
        begin
          FindReads(Formula, Tree, Sheet, Depth + 1);
          if IsVolatile(Tree) then
            FFormulas[Formula].Volatile := True;
        end;
      end;
  end;
  { A1:INDEX(...) reaches cells that only its result tells }
  if (Node.Kind = nkOperator) and (Node.Text = ':') then
    FFormulas[Formula].Volatile := True;
  for I := 0 to Node.Count - 1 do
    FindReads(Formula, Node[I], Sheet, Depth);
end;

procedure TSheetBook.AddFormula(Sheet, Row, Column: Integer);
var
  Index, At: Integer;
  Cell: PSheetCell;
begin
  Cell := FSheets[Sheet].Find(Row, Column);
  if FFreeFormulas <> nil then
  begin
    Index := FFreeFormulas[High(FFreeFormulas)];
    SetLength(FFreeFormulas, Length(FFreeFormulas) - 1);
  end
  else
  begin
    if FFormulaCount = Length(FFormulas) then
    begin
      SetLength(FFormulas, FFormulaCount * 2 + 256);
      SetLength(FPlaceNext, Length(FFormulas));
    end;
    Index := FFormulaCount;
    Inc(FFormulaCount);
  end;
  FFormulas[Index] := Default(TBookFormula);
  FFormulas[Index].Sheet := Sheet;
  FFormulas[Index].Row := Row;
  FFormulas[Index].Column := Column;
  if not (cmUnknown in Cell.Marks) then
    try
      FFormulas[Index].Tree := ParseFormula(Cell.Formula);
    except
      on EFormulaError do;
    end;
  At := HashOf(Sheet, Row, Column) and LongWord(High(FPlaces));
  FPlaceNext[Index] := FPlaces[At];
  FPlaces[At] := Index;
  if FFormulas[Index].Tree <> nil then
  begin
    FFormulas[Index].Volatile := IsVolatile(FFormulas[Index].Tree);
    FindReads(Index, FFormulas[Index].Tree, Sheet, 0);
  end;
end;

procedure TSheetBook.DropFormula(Index: Integer);
var
  I, J, Last, At: Integer;
begin
  for I := 0 to High(FFormulas[Index].Reads) do
    with FAreas[FFormulas[Index].Reads[I]] do
      for J := 0 to High(Readers) do
        if Readers[J] = Index then
        begin
          Last := High(Readers);
          Readers[J] := Readers[Last];
          SetLength(Readers, Last);
          Break;
        end;
  At := HashOf(FFormulas[Index].Sheet, FFormulas[Index].Row, FFormulas[Index].Column) and
    LongWord(High(FPlaces));
  if FPlaces[At] = Index then
    FPlaces[At] := FPlaceNext[Index]
  else
  begin
    I := FPlaces[At];
    while FPlaceNext[I] <> Index do
      I := FPlaceNext[I];
    FPlaceNext[I] := FPlaceNext[Index];
  end;
  FFormulas[Index].Tree.Free;
  FFormulas[Index] := Default(TBookFormula);
  FFormulas[Index].Sheet := -1;
  SetLength(FFreeFormulas, Length(FFreeFormulas) + 1);
  FFreeFormulas[High(FFreeFormulas)] := Index;
end;

function TSheetBook.FormulaAt(Sheet, Row, Column: Integer): Integer;
begin
  if FPlaces = nil then
    Exit(-1);
  Result := FPlaces[HashOf(Sheet, Row, Column) and LongWord(High(FPlaces))];
  while Result >= 0 do
  begin
    if (FFormulas[Result].Row = Row) and (FFormulas[Result].Column = Column) and
      (FFormulas[Result].Sheet = Sheet) then
      Exit;
    Result := FPlaceNext[Result];
  end;
end;

procedure TSheetBook.BuildGraph;
var
  I, Row, At: Integer;
begin
  if FReady then
    Exit;
  ClearGraph;
  Rehash;
  SetLength(FBlocks, Length(FSheets));
  for I := 0 to High(FSheets) do
    for Row := 0 to FSheets[I].RowCount - 1 do
      for At := 0 to High(FSheets[I].State.Rows[Row].Cells) do
        if FSheets[I].State.Rows[Row].Cells[At].Formula <> '' then
        begin
          AddFormula(I, Row, FSheets[I].State.Rows[Row].Cells[At].Column);
          if FFormulaCount + FAreaCount > Length(FHash) then
            Rehash;
        end;
  FReady := True;
end;

procedure TSheetBook.FormulaChanged(Sheet, Row, Column: Integer);
var
  At: Integer;
  Cell: PSheetCell;
begin
  if not FReady then
    Exit;
  At := FormulaAt(Sheet, Row, Column);
  if At >= 0 then
    DropFormula(At);
  Cell := FSheets[Sheet].Find(Row, Column);
  if (Cell <> nil) and (Cell.Formula <> '') then
    AddFormula(Sheet, Row, Column);
  if FFormulaCount + FAreaCount > Length(FHash) then
    Rehash;
end;

{ Working out }

type
  TNumberList = record
    Items: array of Integer;
    Count: Integer;
    procedure Add(Value: Integer);
  end;

procedure TNumberList.Add(Value: Integer);
begin
  if Count = Length(Items) then
    SetLength(Items, Count * 2 + 64);
  Items[Count] := Value;
  Inc(Count);
end;

procedure TSheetBook.CalculatePass(const Changed: TCellPlaces;
  const Regions: array of TReadArea; All: Boolean);
var
  Waiting, Reached, Queue, Found: TNumberList;
  I, J, Head, Index: Integer;

  procedure Wake(Formula: Integer);
  begin
    if FFormulas[Formula].State <> fsClean then
      Exit;
    FFormulas[Formula].State := fsWaiting;
    FFormulas[Formula].Pending := 0;
    FFormulas[Formula].Released := False;
    Waiting.Add(Formula);
  end;

  procedure Reach(Area: Integer);
  var
    K: Integer;
  begin
    if FAreas[Area].Reached then
      Exit;
    FAreas[Area].Reached := True;
    FAreas[Area].Pending := 0;
    Reached.Add(Area);
    for K := 0 to High(FAreas[Area].Readers) do
      Wake(FAreas[Area].Readers[K]);
  end;

  { What: 0 wakes the readers of a cell, 1 counts the cell as one to wait for, 2 says that
    it is ready, and 3 only lists the areas }
  procedure Touch(Area, What: Integer);
  var
    K, Reader: Integer;
  begin
    case What of
      0: Reach(Area);
      1: Inc(FAreas[Area].Pending);
      3: Found.Add(FFormulaCount + Area);
    else
      Dec(FAreas[Area].Pending);
      if FAreas[Area].Pending = 0 then
        for K := 0 to High(FAreas[Area].Readers) do
        begin
          Reader := FAreas[Area].Readers[K];
          Dec(FFormulas[Reader].Pending);
          if FFormulas[Reader].Pending = 0 then
            Queue.Add(Reader);
        end;
    end;
  end;

  procedure EachReader(Sheet, Row, Column, What: Integer);
  var
    K, Block: Integer;
  begin
    K := FHash[HashOf(Sheet, Row, Column) and LongWord(High(FHash))];
    while K >= 0 do
    begin
      if (FAreas[K].Sheet = Sheet) and (FAreas[K].Area.Row = Row) and
        (FAreas[K].Area.Column = Column) and FAreas[K].Area.IsCell then
        Touch(K, What);
      K := FAreas[K].Next;
    end;
    Block := Row div BlockRows;
    if (Sheet <= High(FBlocks)) and (Block <= High(FBlocks[Sheet])) then
      for K := 0 to High(FBlocks[Sheet][Block]) do
        if FAreas[FBlocks[Sheet][Block][K]].Area.Contains(Row, Column) then
          Touch(FBlocks[Sheet][Block][K], What);
    for K := 0 to High(FWide) do
      if (FAreas[FWide[K]].Sheet = Sheet) and FAreas[FWide[K]].Area.Contains(Row, Column) then
        Touch(FWide[K], What);
  end;

  procedure SetCircular(Formula: Integer);
  var
    Cell: PSheetCell;
  begin
    with FFormulas[Formula] do
      Cell := FSheets[Sheet].Edit(Row, Column);
    if (Cell = nil) or (cmUnknown in Cell.Marks) then
      Exit;
    if not SameValue(Cell.Value, NumberValue(0)) then
      Include(Cell.Marks, cmResult);
    Cell.Value := NumberValue(0);
    Cell.Marks := Cell.Marks + [cmCircular] - [cmStale];
  end;

  procedure RunQueue;
  begin
    while Head < Queue.Count do
    begin
      Index := Queue.Items[Head];
      Inc(Head);
      if FFormulas[Index].Released then
        Continue;
      if FFormulas[Index].State = fsWaiting then
        RunFormula(Index);
      FFormulas[Index].Released := True;
      with FFormulas[Index] do
        EachReader(Sheet, Row, Column, 2);
    end;
  end;

  { Finds the formulas that need their own result (Tarjan's strongly connected components),
    gives them 0 and lets the others go on. The nodes are the formulas, and behind them the
    areas that they stand in. }
  function BreakCircles: Boolean;
  type
    TVisit = record
      Node, Next: Integer;
      Links: TNumberList;
    end;
  var
    Number, Lowest: array of Integer;
    Stacked: array of Boolean;
    Stack, Circles: TNumberList;
    Visits: array of TVisit;
    Depth, Counter, N, Node, Other, Size: Integer;

    procedure Enter(NewNode: Integer);
    var
      K: Integer;
    begin
      Inc(Counter);
      Number[NewNode] := Counter;
      Lowest[NewNode] := Counter;
      Stack.Add(NewNode);
      Stacked[NewNode] := True;
      if Depth = Length(Visits) then
        SetLength(Visits, Depth * 2 + 16);
      Visits[Depth].Node := NewNode;
      Visits[Depth].Next := 0;
      Visits[Depth].Links := Default(TNumberList);
      if NewNode < FFormulaCount then
      begin
        Found := Default(TNumberList);
        with FFormulas[NewNode] do
          EachReader(Sheet, Row, Column, 3);
        Visits[Depth].Links := Found;
      end
      else
        for K := 0 to High(FAreas[NewNode - FFormulaCount].Readers) do
          Visits[Depth].Links.Add(FAreas[NewNode - FFormulaCount].Readers[K]);
      Inc(Depth);
    end;

  begin
    Circles := Default(TNumberList);
    Stack := Default(TNumberList);
    Number := nil;
    Counter := 0;
    Depth := 0;
    for N := 0 to Waiting.Count - 1 do
    begin
      if FFormulas[Waiting.Items[N]].State <> fsWaiting then
        Continue;
      if Number = nil then
      begin
        SetLength(Number, FFormulaCount + FAreaCount);
        SetLength(Lowest, Length(Number));
        SetLength(Stacked, Length(Number));
      end;
      if Number[Waiting.Items[N]] > 0 then
        Continue;
      Enter(Waiting.Items[N]);
      while Depth > 0 do
      begin
        Node := Visits[Depth - 1].Node;
        if Visits[Depth - 1].Next < Visits[Depth - 1].Links.Count then
        begin
          Other := Visits[Depth - 1].Links.Items[Visits[Depth - 1].Next];
          Inc(Visits[Depth - 1].Next);
          if Number[Other] = 0 then
            Enter(Other)
          else if Stacked[Other] then
            Lowest[Node] := Min(Lowest[Node], Number[Other]);
          Continue;
        end;
        Dec(Depth);
        if Depth > 0 then
          Lowest[Visits[Depth - 1].Node] := Min(Lowest[Visits[Depth - 1].Node], Lowest[Node]);
        if Lowest[Node] < Number[Node] then
          Continue;
        Size := 0;
        repeat
          Dec(Stack.Count);
          Other := Stack.Items[Stack.Count];
          Stacked[Other] := False;
          Inc(Size);
          if (Other < FFormulaCount) and ((Size > 1) or (Other <> Node)) then
            Circles.Add(Other);
        until Other = Node;
      end;
    end;
    for N := 0 to Circles.Count - 1 do
    begin
      SetCircular(Circles.Items[N]);
      FFormulas[Circles.Items[N]].State := fsDone;
      Queue.Add(Circles.Items[N]);
    end;
    Result := Circles.Count > 0;
  end;

begin
  BuildGraph;
  Waiting := Default(TNumberList);
  Reached := Default(TNumberList);
  Queue := Default(TNumberList);
  for I := 0 to FFormulaCount - 1 do
    if (FFormulas[I].Sheet >= 0) and (All or FFormulas[I].Volatile) then
      Wake(I);
  for I := 0 to High(Changed) do
  begin
    Index := FormulaAt(Changed[I].Sheet, Changed[I].Row, Changed[I].Column);
    if Index >= 0 then
      Wake(Index);
    EachReader(Changed[I].Sheet, Changed[I].Row, Changed[I].Column, 0);
  end;
  for I := 0 to High(Regions) do
    for J := 0 to FAreaCount - 1 do
      if (FAreas[J].Sheet = Regions[I].Sheet) and
        FAreas[J].Area.Overlaps(Regions[I].Area) then
        Reach(J);
  { Everything behind them }
  Head := 0;
  while Head < Waiting.Count do
  begin
    with FFormulas[Waiting.Items[Head]] do
      EachReader(Sheet, Row, Column, 0);
    Inc(Head);
  end;
  { Who waits for whom }
  for I := 0 to Waiting.Count - 1 do
    with FFormulas[Waiting.Items[I]] do
      EachReader(Sheet, Row, Column, 1);
  for I := 0 to Reached.Count - 1 do
    if FAreas[Reached.Items[I]].Pending > 0 then
      for J := 0 to High(FAreas[Reached.Items[I]].Readers) do
        Inc(FFormulas[FAreas[Reached.Items[I]].Readers[J]].Pending);
  for I := 0 to Waiting.Count - 1 do
    if FFormulas[Waiting.Items[I]].Pending = 0 then
      Queue.Add(Waiting.Items[I]);
  Head := 0;
  RunQueue;
  { What is left waits for itself, or for something that does }
  if BreakCircles then
    RunQueue;
  for I := 0 to Waiting.Count - 1 do
    FFormulas[Waiting.Items[I]].State := fsClean;
  for I := 0 to Reached.Count - 1 do
    FAreas[Reached.Items[I]].Reached := False;
end;

procedure TSheetBook.RunFormula(Index: Integer);
var
  Cell: PSheetCell;
  Value: TFormulaResult;
  Known: Boolean;
begin
  FFormulas[Index].State := fsRunning;
  Inc(FDepth);
  Known := False;
  Value := Default(TFormulaResult);
  try
    with FFormulas[Index] do
    begin
      Cell := FSheets[Sheet].Find(Row, Column);
      if Tree <> nil then
        try
          Value := EvaluateFormula(Self, Tree, Sheet, Row, Column, cmArray in Cell.Marks);
          Known := True;
        except
          on EUnknownFormula do;
          on EFormulaError do;
          on EMathError do
          begin
            Value := PlainError(ErrNum);
            Known := True;
          end;
        end;
    end;
  finally
    Dec(FDepth);
  end;
  FFormulas[Index].State := fsDone;
  with FFormulas[Index] do
    if Known then
      StoreResult(Index, Value)
    else
    begin
      { Keeps what the file says. A formula that never had a result says that it is unknown. }
      Cell := FSheets[Sheet].Edit(Row, Column);
      if cmStale in Cell.Marks then
        Cell.Value := ErrorValue(ErrName);
      Cell.Marks := Cell.Marks - [cmStale, cmCircular];
    end;
end;

procedure TSheetBook.NoteSpill(Sheet, Row, Column: Integer);
begin
  AddPlace(FSpills, Sheet, Row, Column);
end;

{ Empties the cells that an array has filled, but for those in Keep }
procedure TSheetBook.Unspill(Sheet, Row, Column: Integer; const Keep: TCellArea);
var
  At, R, C: Integer;
  Area: TCellArea;
  Cell: PSheetCell;
begin
  At := FSheets[Sheet].ArrayAt(Row, Column);
  if At < 0 then
    Exit;
  Area := FSheets[Sheet].State.Arrays[At].Area;
  if (Area.Row <> Row) or (Area.Column <> Column) then
    Exit;
  for R := Area.Row to Area.LastRow do
    for C := Area.Column to Area.LastColumn do
    begin
      if Keep.Contains(R, C) then
        Continue;
      Cell := FSheets[Sheet].Edit(R, C);
      if (Cell = nil) or not (cmSpilled in Cell.Marks) then
        Continue;
      Cell.Value := EmptyValue;
      Cell.Marks := Cell.Marks - [cmSpilled] + [cmContent];
      NoteSpill(Sheet, R, C);
    end;
end;

procedure TSheetBook.DropArray(Sheet, Row, Column: Integer);
var
  At, I: Integer;
begin
  At := FSheets[Sheet].ArrayAt(Row, Column);
  if At < 0 then
    Exit;
  Unspill(Sheet, Row, Column, CellArea(Row, Column, Row, Column));
  with FSheets[Sheet] do
  begin
    for I := At to High(State.Arrays) - 1 do
      State.Arrays[I] := State.Arrays[I + 1];
    SetLength(State.Arrays, High(State.Arrays));
  end;
end;

{ Fills the cells around with an array }
procedure TSheetBook.Spill(Index: Integer; const Value: TFormulaResult; Row, Column: Integer);
var
  At, R, C, Sheet: Integer;
  Area: TCellArea;
  Cell: PSheetCell;
  New: TSheetCell;
  Fixed, Blocked: Boolean;
  Item: TSheetValue;
begin
  Sheet := FFormulas[Index].Sheet;
  with FSheets[Sheet] do
  begin
    At := ArrayAt(Row, Column);
    if (At >= 0) and ((State.Arrays[At].Area.Row <> Row) or
      (State.Arrays[At].Area.Column <> Column)) then
      At := -1;
    { The array formulas of old have a size that people chose }
    Fixed := (At >= 0) and not State.Arrays[At].Dynamic;
    if Fixed then
      Area := State.Arrays[At].Area
    else
      Area := CellArea(Row, Column, Min(MaxSheetRows, Row + Value.Rows) - 1,
        Min(MaxSheetColumns, Column + Value.Columns) - 1);
    Blocked := False;
    if not Fixed then
      for R := Area.Row to Area.LastRow do
        for C := Area.Column to Area.LastColumn do
        begin
          if (R = Row) and (C = Column) then
            Continue;
          Cell := Find(R, C);
          if (Cell <> nil) and ((Cell.Formula <> '') or ((Cell.Value.Kind <> vkEmpty) and
            not (cmSpilled in Cell.Marks))) then
            Blocked := True;
          if (cmSpilled in CellAt(R, C).Marks) and (ArrayAt(R, C) >= 0) and
            (ArrayAt(R, C) <> At) then
            Blocked := True;
          if Blocked then
            Break;
        end;
    if Blocked then
      Area := CellArea(Row, Column, Row, Column);
    if not Fixed then
      Unspill(Sheet, Row, Column, Area);
    if At < 0 then
    begin
      At := Length(State.Arrays);
      SetLength(State.Arrays, At + 1);
      State.Arrays[At].Dynamic := True;
      State.Arrays[At].Area := CellArea(Row, Column, Row, Column);
    end;
    if not SameArea(State.Arrays[At].Area, Area) then
    begin
      State.Arrays[At].Area := Area;
      Cell := Edit(Row, Column);
      { The formula in the file names the area }
      Include(Cell.Marks, cmContent);
    end;
    if Blocked then
    begin
      Cell := Edit(Row, Column);
      Cell.Value := ErrorValue(ErrSpill);
      Include(Cell.Marks, cmResult);
      Exit;
    end;
    for R := Area.Row to Area.LastRow do
      for C := Area.Column to Area.LastColumn do
      begin
        if (R = Row) and (C = Column) then
          Continue;
        Item := ItemOf(Value, R - Row, C - Column);
        if Item.Kind = vkEmpty then
          Item := NumberValue(0);
        New := CellAt(R, C);
        if (cmSpilled in New.Marks) and SameValue(New.Value, Item) then
          Continue;
        New.Value := Item;
        New.Marks := New.Marks + [cmSpilled, cmContent];
        Put(R, New);
        NoteSpill(Sheet, R, C);
      end;
  end;
end;

procedure TSheetBook.StoreResult(Index: Integer; const Value: TFormulaResult);
var
  Cell: PSheetCell;
  Item: TSheetValue;
  Place: TCellPlace;
begin
  with FFormulas[Index] do
    Place := CellPlace(Sheet, Row, Column);
  Item := SingleValue(Self, Value, Place.Row, Place.Column);
  { A formula that finds an empty cell shows 0 }
  if Item.Kind = vkEmpty then
    Item := NumberValue(0);
  Cell := FSheets[Place.Sheet].Edit(Place.Row, Place.Column);
  if not SameValue(Cell.Value, Item) or (cmStale in Cell.Marks) then
    Include(Cell.Marks, cmResult);
  Cell.Value := Item;
  Cell.Marks := Cell.Marks - [cmStale, cmCircular];
  if cmArray in Cell.Marks then
    Spill(Index, Value, Place.Row, Place.Column);
end;

procedure TSheetBook.Calculate(const Changed: TCellPlaces);
var
  Turn: Integer;
  Next: TCellPlaces;
begin
  CalculatePass(Changed, [], False);
  { Cells that arrays have filled can be read by others }
  for Turn := 1 to 10 do
  begin
    if FSpills = nil then
      Exit;
    Next := FSpills;
    FSpills := nil;
    CalculatePass(Next, [], False);
  end;
end;

procedure TSheetBook.CalculateRegion(Sheet: Integer; const Area: TCellArea);
var
  Region: array[0..0] of TReadArea;
  Next: TCellPlaces;
begin
  Region[0] := Default(TReadArea);
  Region[0].Sheet := Sheet;
  Region[0].Area := Area;
  FSpills := nil;
  CalculatePass(nil, Region, False);
  Next := FSpills;
  if Next <> nil then
    Calculate(Next);
end;

procedure TSheetBook.CalculateAll;
var
  Next: TCellPlaces;
begin
  FSpills := nil;
  CalculatePass(nil, [], True);
  Next := FSpills;
  if Next <> nil then
    Calculate(Next);
end;

procedure TSheetBook.CalculateStale;
var
  Places: TCellPlaces;
  I, Row, At, Count: Integer;
begin
  Places := nil;
  Count := 0;
  for I := 0 to High(FSheets) do
    for Row := 0 to FSheets[I].RowCount - 1 do
      for At := 0 to High(FSheets[I].State.Rows[Row].Cells) do
        if cmStale in FSheets[I].State.Rows[Row].Cells[At].Marks then
        begin
          if Count = Length(Places) then
            SetLength(Places, Count * 2 + 64);
          Places[Count] := CellPlace(I, Row, FSheets[I].State.Rows[Row].Cells[At].Column);
          Inc(Count);
        end;
  SetLength(Places, Count);
  if Count > 0 then
    Calculate(Places);
end;

end.
