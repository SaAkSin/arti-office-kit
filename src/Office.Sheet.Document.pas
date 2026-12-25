{ A workbook that is open: reading it, editing it with undo, and writing it.

  Edits work on the sheets in memory. What rows and columns, names of sheets and other parts
  of the file go through is noted beside them and is done to the texts of the file when it is
  saved. A file that nobody changed keeps its bytes. }
unit Office.Sheet.Document;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Office.Sheet.Types, Office.Sheet.Refs, Office.Sheet.Styles, Office.Sheet.Model,
  Office.Sheet.Book, Office.Sheet.Package, Office.Sheet.Structure, Office.Sheet.NumberFormat;

type
  { An edit that cannot be done. The message is for people. }
  ESheetEdit = class(Exception);

  TBorderKind = (bkNone, bkAll, bkOutline, bkInside, bkLeft, bkRight, bkTop, bkBottom);

  TCellEdit = record
    Sheet, Row: Integer;
    HadOld, HasNew: Boolean;
    Old, New: TSheetCell;
  end;

  TBookState = record
    Sheets: array of TSheetState;
    Parts: TPartTexts;
    Active: Integer;
  end;

  TUndoStep = record
    Title: string;
    Edits: array of TCellEdit;
    Count: Integer;
    { Edits that move cells keep the whole book instead }
    HasState: Boolean;
    State: TBookState;
    { Where the edit was, to show it again }
    Sheet: Integer;
    Area: TCellArea;
    { Steps with the same number are taken back together. 0 is for a step of its own. }
    Group: Integer;
  end;

  { Cells that were copied }
  TCellBlock = record
    Rows, Columns: Integer;
    { Row by row }
    Cells: array of TSheetCell;
    Merges: TCellAreas;
    { Where they come from, for the references in their formulas }
    Sheet, Row, Column: Integer;
    { The cells move when they are put in }
    Cut: Boolean;
  end;

  TPasteKind = (pkAll, pkValues, pkFormats);

  { What a number looked like that was shown before }
  TKnownNumber = record
    Used, Date1904: Boolean;
    Bits: Int64;
    Pattern: string;
    Shown: TFormattedValue;
  end;

  TSheetDocument = class
  private
    FKnown: array[0..4095] of TKnownNumber;
    FBook: TSheetBook;
    FStyles: TStylesheet;
    FPackage: TSheetPackage;
    FActive: Integer;
    FUndo, FRedo: array of TUndoStep;
    FGroup, FLastGroup: Integer;
    FStep: TUndoStep;
    FDepth: Integer;
    FChangedCells: TCellPlaces;
    FAllChanged: Boolean;
    FTables: array of TBookTable;
    { The names of new columns are being written }
    FNaming: Boolean;
    FVersion, FSavedVersion, FLastVersion: Integer;
    FVersions, FRedoVersions: array of Integer;
    FOnChange: TNotifyEvent;
    function GetModified: Boolean;
    function GetSheet(Index: Integer): TSheet;
    function GetSheetCount: Integer;
    function GetCanUndo: Boolean;
    function GetCanRedo: Boolean;
    procedure Load;
    procedure ReadNames;
    procedure ReadTables;
    function KeepState: TBookState;
    procedure BringBack(const State: TBookState);
    procedure BeginEdit(const Title: string; Sheet: Integer; const Area: TCellArea;
      WithState: Boolean);
    procedure EndEdit;
    procedure CancelEdit;
    procedure Recalculate;
    procedure WriteCell(Sheet, Row: Integer; const Cell: TSheetCell);
    procedure PutBack(Sheet, Row, Column: Integer; Has: Boolean; const Cell: TSheetCell);
    procedure NoteChange(Sheet: Integer; const Change: TSheetChange);
    procedure SwapStep(var Step: TUndoStep; Undoing: Boolean);
    procedure CheckArrays(Sheet: Integer; const Area: TCellArea);
    procedure CheckLines(Sheet: Integer; const Shift: TLineShift);
    procedure MoveParts(Sheet: Integer; const Shift: TLineShift);
    procedure MoveFormulas(Sheet: Integer; const Shift: TLineShift);
    procedure StyleCell(Sheet, Row, Column: Integer; const Change: TStyleChange);
    function LimitArea(Sheet: Integer; const Area: TCellArea): TCellArea;
    procedure ReadEntry(const Text: string; var Cell: TSheetCell);
    procedure Changed;
  public
    constructor Create;
    constructor CreateFrom(const Bytes: TBytes);
    destructor Destroy; override;
    function Save(NowUtc: TDateTime): TBytes;
    procedure MarkSaved;

    { What a cell shows, and what is in it when it is edited }
    function EditText(Sheet, Row, Column: Integer): string;
    function CellLook(Sheet, Row, Column: Integer): TCellLook;
    { What a cell shows, with the color that the format asks for }
    function ShownText(Sheet, Row, Column: Integer; out HasColor: Boolean;
      out Color: LongWord): string; overload;
    function ShownText(Sheet, Row, Column: Integer): string; overload;
    { The same with everything that the format says }
    function Shown(Sheet, Row, Column: Integer): TFormattedValue;

    { What a person typed. A formula that cannot be read raises ESheetEdit. }
    procedure SetText(Sheet, Row, Column: Integer; const Text: string);
    { The same text in all cells }
    procedure SetTexts(Sheet: Integer; const Area: TCellArea; const Text: string);
    procedure ClearContents(Sheet: Integer; const Areas: TCellAreas);
    procedure ClearFormats(Sheet: Integer; const Areas: TCellAreas);
    procedure SetStyle(Sheet: Integer; const Areas: TCellAreas; const Change: TStyleChange);
    procedure SetBorders(Sheet: Integer; const Areas: TCellAreas; Kind: TBorderKind;
      const Line: TSheetLine);
    { One place more or less behind the point }
    procedure ChangeDecimals(Sheet: Integer; const Areas: TCellAreas; Change: Integer);
    procedure InsertLines(Sheet: Integer; Axis: TSheetAxis; Index, Count: Integer);
    procedure DeleteLines(Sheet: Integer; Axis: TSheetAxis; Index, Count: Integer);
    procedure MergeCells(Sheet: Integer; const Area: TCellArea; Center: Boolean);
    procedure UnmergeCells(Sheet: Integer; const Area: TCellArea);
    { Points for rows and letters for columns. Below 0 is the usual size. }
    procedure SetSize(Sheet: Integer; Axis: TSheetAxis; First, Last: Integer; Size: Double);
    procedure SetHidden(Sheet: Integer; Axis: TSheetAxis; First, Last: Integer;
      Hidden: Boolean);
    procedure Freeze(Sheet, Rows, Columns: Integer);
    function CopyBlock(Sheet: Integer; const Area: TCellArea): TCellBlock;
    { Fills Target when the block fits into it several times. Returns the area that was
      filled. }
    function PasteBlock(Sheet: Integer; const Target: TCellArea; const Block: TCellBlock;
      Kind: TPasteKind): TCellArea;
    { Lines with tabs between the cells, as other programs give them }
    function PasteText(Sheet, Row, Column: Integer; const Text: string): TCellArea;
    { Goes on from Source into the rest of Target: copies formulas and goes on counting }
    procedure Fill(Sheet: Integer; const Source, Target: TCellArea);
    { The first row stays when it is a heading }
    procedure SortRows(Sheet: Integer; const Area: TCellArea; Column: Integer;
      Descending, HasHeading: Boolean);
    { Finds the next cell with the text, going on behind this one }
    function FindText(Sheet: Integer; const Text: string; Backward: Boolean; var Row,
      Column: Integer): Boolean;
    { How many cells were changed }
    function ReplaceText(Sheet: Integer; const Areas: TCellAreas; const Text,
      Replacement: string): Integer;

    { Sheets. Add returns the number of the new one. }
    function AddSheet: Integer;
    procedure RenameSheet(Index: Integer; const Name: string);
    procedure DeleteSheet(Index: Integer);
    procedure MoveSheet(From, Target: Integer);
    procedure HideSheet(Index: Integer; Hidden: Boolean);

    { The edits between these two are taken back at once. }
    procedure BeginGroup;
    procedure EndGroup;
    { Many calls of SetText between these two are one edit, and are worked out once. }
    procedure BeginTexts(Sheet: Integer; const Area: TCellArea);
    procedure EndTexts;
    { Another text for each state that undo and redo know }
    function StepMark: string;
    procedure Undo(out Sheet: Integer; out Area: TCellArea);
    procedure Redo(out Sheet: Integer; out Area: TCellArea);
    { The texts of an area with tabs and line ends }
    function AreaText(Sheet: Integer; const Area: TCellArea): string;
    property Book: TSheetBook read FBook;
    property Package: TSheetPackage read FPackage;
    property Styles: TStylesheet read FStyles;
    property Sheets[Index: Integer]: TSheet read GetSheet; default;
    property SheetCount: Integer read GetSheetCount;
    { Only what the file says which sheet to show }
    property Active: Integer read FActive write FActive;
    property Modified: Boolean read GetModified;
    property CanUndo: Boolean read GetCanUndo;
    property CanRedo: Boolean read GetCanRedo;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

implementation

uses
  Math, StrUtils, Office.ZipGate, Office.ZipArchive, Office.Sheet.Xml, Office.Sheet.Formula,
  Office.Sheet.Evaluate, Office.Sheet.FutureFunctions, Office.Sheet.Writer;

const
  MostSteps = 100;
  { An assistant makes many steps that belong together. }
  MostGrouped = 1000;

function CompareCells(const A, B: TSheetCell): Boolean;
begin
  Result := (A.Style = B.Style) and (A.Formula = B.Formula) and SameValue(A.Value, B.Value) and
    (A.Marks = B.Marks);
end;

{ TSheetDocument }

constructor TSheetDocument.Create;
begin
  CreateFrom(EmptyWorkbook('Sheet1'));
end;

constructor TSheetDocument.CreateFrom(const Bytes: TBytes);
begin
  inherited Create;
  if (Length(Bytes) > 8) and (Bytes[0] = $D0) and (Bytes[1] = $CF) then
    raise ESheetEdit.Create('암호로 잠겼거나 예전 형식(xls)인 파일은 열 수 없습니다.');
  CheckZip(Bytes, DefaultZipLimits);
  FPackage := TSheetPackage.Create(Bytes);
  FBook := TSheetBook.Create;
  Load;
end;

destructor TSheetDocument.Destroy;
begin
  FBook.Free;
  FStyles.Free;
  FPackage.Free;
  inherited;
end;

function TSheetDocument.GetSheet(Index: Integer): TSheet;
begin
  Result := FBook[Index];
end;

function TSheetDocument.GetSheetCount: Integer;
begin
  Result := FBook.SheetCount;
end;

function TSheetDocument.GetModified: Boolean;
begin
  Result := FVersion <> FSavedVersion;
end;

function TSheetDocument.GetCanUndo: Boolean;
begin
  Result := FUndo <> nil;
end;

function TSheetDocument.GetCanRedo: Boolean;
begin
  Result := FRedo <> nil;
end;

procedure TSheetDocument.Load;
var
  Entries: TSheetEntries;
  Names: TPartNames;
  Texts: TSharedTexts;
  Styles, Theme: string;
  Sheet: TSheet;
  Reader: TTagReader;
  I, Row, At: Integer;
  Volatile: Boolean;
begin
  Entries := FPackage.Sheets;
  if Entries = nil then
    raise ESheetEdit.Create('시트가 없는 통합 문서입니다.');
  Texts := nil;
  Names := FPackage.Related(FPackage.WorkbookPart, 'sharedStrings');
  if Names <> nil then
    Texts := ReadSharedTexts(FPackage.Read(Names[0]));
  Styles := DefaultStylesXml;
  Names := FPackage.Related(FPackage.WorkbookPart, 'styles');
  if Names <> nil then
    Styles := FPackage.Read(Names[0]);
  Theme := '';
  Names := FPackage.Related(FPackage.WorkbookPart, 'theme');
  if Names <> nil then
    Theme := FPackage.Read(Names[0]);
  FStyles := TStylesheet.Create(Styles, Theme);
  Reader.Init(FPackage.Read(FPackage.WorkbookPart));
  while Reader.Next do
    if Reader.Name = 'workbookPr' then
    begin
      FBook.Date1904 := Reader.Flag('date1904', False);
      Break;
    end;
  Volatile := False;
  for I := 0 to High(Entries) do
  begin
    Sheet := TSheet.Create;
    FBook.InsertSheet(I, Sheet);
    Sheet.State.Name := Entries[I].Name;
    Sheet.State.Part := Entries[I].Part;
    Sheet.State.IsWorksheet := Entries[I].IsWorksheet;
    Sheet.State.Hidden := Entries[I].State <> 'visible';
    Sheet.State.VeryHidden := Entries[I].State = 'veryHidden';
    if not Entries[I].IsWorksheet then
      Continue;
    Sheet.ReadXml(FPackage.Read(Entries[I].Part), Texts);
    for Row := 0 to Sheet.RowCount - 1 do
      for At := 0 to High(Sheet.State.Rows[Row].Cells) do
        with Sheet.State.Rows[Row].Cells[At] do
          Volatile := Volatile or ((Formula <> '') and ((Pos('TODAY(', Formula) > 0) or
            (Pos('NOW(', Formula) > 0)));
  end;
  FActive := EnsureRange(FPackage.ActiveSheet, 0, FBook.SheetCount - 1);
  while (FActive < FBook.SheetCount - 1) and FBook[FActive].State.Hidden do
    Inc(FActive);
  ReadNames;
  ReadTables;
  FBook.CalculateStale;
  if Volatile then
    FBook.Calculate(nil);
end;

procedure TSheetDocument.ReadNames;
var
  Reader: TTagReader;
  Name: string;
  Sheet: Integer;
begin
  FBook.ClearNames;
  Reader.Init(FPackage.Read(FPackage.WorkbookPart));
  while Reader.Next do
    if (Reader.Name = 'definedName') and (Reader.Kind = tkOpen) then
    begin
      Name := Reader.Attribute('name');
      Sheet := Reader.Whole('localSheetId', -1);
      FBook.AddName(Name, FormulaFromFile(Reader.Text), Sheet);
    end;
end;

procedure TSheetDocument.ReadTables;
var
  I, J: Integer;
  Names: TPartNames;
  Table: TBookTable;
  Text: string;
  Reader: TTagReader;
begin
  FBook.ClearTables;
  FTables := nil;
  for I := 0 to FBook.SheetCount - 1 do
  begin
    Names := FPackage.Related(FBook[I].State.Part, 'table');
    for J := 0 to High(Names) do
    begin
      Table := Default(TBookTable);
      Text := FPackage.Read(Names[J]);
      Table.Part := Names[J];
      Table.Sheet := I;
      if not TableArea(Text, Table.Area, Table.Name, Table.HeaderRows, Table.TotalsRows) then
        Continue;
      Reader.Init(Text);
      while Reader.Next do
        if (Reader.Name = 'tableColumn') and (Reader.Kind <> tkClose) then
        begin
          SetLength(Table.Columns, Length(Table.Columns) + 1);
          Table.Columns[High(Table.Columns)] := DecodeCellText(Reader.Attribute('name'));
        end;
      FBook.AddTable(Table);
      SetLength(FTables, Length(FTables) + 1);
      FTables[High(FTables)] := Table;
    end;
  end;
end;

{ Undo }

function TSheetDocument.KeepState: TBookState;
var
  I: Integer;
begin
  Result.Parts := FPackage.Snapshot;
  Result.Active := FActive;
  SetLength(Result.Sheets, FBook.SheetCount);
  for I := 0 to High(Result.Sheets) do
  begin
    Result.Sheets[I] := FBook[I].State;
    { Rows make their cells their own before they change them. The lists have to be copied. }
    Result.Sheets[I].Rows := Copy(FBook[I].State.Rows);
    Result.Sheets[I].Columns := Copy(FBook[I].State.Columns);
    Result.Sheets[I].Merges := Copy(FBook[I].State.Merges);
    Result.Sheets[I].Arrays := Copy(FBook[I].State.Arrays);
    Result.Sheets[I].Changes := Copy(FBook[I].State.Changes);
  end;
end;

procedure TSheetDocument.BringBack(const State: TBookState);
var
  I: Integer;
  Sheet: TSheet;
begin
  while FBook.SheetCount > 0 do
    FBook.ExtractSheet(FBook.SheetCount - 1).Free;
  for I := 0 to High(State.Sheets) do
  begin
    Sheet := TSheet.Create;
    Sheet.State := State.Sheets[I];
    FBook.InsertSheet(I, Sheet);
  end;
  FPackage.Restore(State.Parts);
  FActive := State.Active;
  ReadNames;
  ReadTables;
end;

procedure TSheetDocument.BeginEdit(const Title: string; Sheet: Integer;
  const Area: TCellArea; WithState: Boolean);
begin
  Inc(FDepth);
  if FDepth > 1 then
    Exit;
  FStep := Default(TUndoStep);
  FStep.Title := Title;
  FStep.Sheet := Sheet;
  FStep.Area := Area;
  FStep.HasState := WithState;
  if WithState then
    FStep.State := KeepState;
  FChangedCells := nil;
  FAllChanged := False;
end;

procedure TSheetDocument.Recalculate;
var
  I, J: Integer;
  Cell: PSheetCell;
  Places: TCellPlaces;
begin
  Places := FChangedCells;
  FChangedCells := nil;
  { An array that found no room tries again }
  for I := 0 to FBook.SheetCount - 1 do
    for J := 0 to High(FBook[I].State.Arrays) do
      with FBook[I].State.Arrays[J].Area do
      begin
        Cell := FBook[I].Find(Row, Column);
        if (Cell <> nil) and (Cell.Value.Kind = vkError) and (Cell.Value.Text = '#SPILL!') then
          AddPlace(Places, I, Row, Column);
      end;
  if FAllChanged then
    FBook.CalculateAll
  else
    FBook.Calculate(Places);
  FAllChanged := False;
end;

procedure TSheetDocument.EndEdit;
var
  I: Integer;
begin
  Dec(FDepth);
  if FDepth > 0 then
    Exit;
  if not FStep.HasState and (FStep.Count = 0) then
    Exit;
  Recalculate;
  SetLength(FStep.Edits, FStep.Count);
  if (Length(FUndo) >= MostGrouped) or (Length(FUndo) >= MostSteps) and (FGroup = 0) then
  begin
    for I := 1 to High(FUndo) do
    begin
      FUndo[I - 1] := FUndo[I];
      FVersions[I - 1] := FVersions[I];
    end;
    SetLength(FUndo, High(FUndo));
    SetLength(FVersions, High(FVersions));
  end;
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)] := FStep;
  FUndo[High(FUndo)].Group := FGroup;
  SetLength(FVersions, Length(FUndo));
  FVersions[High(FVersions)] := FVersion;
  FRedo := nil;
  FRedoVersions := nil;
  Inc(FLastVersion);
  FVersion := FLastVersion;
  FStep := Default(TUndoStep);
  Changed;
end;

{ An edit that failed half way leaves nothing behind }
procedure TSheetDocument.CancelEdit;
var
  I: Integer;
begin
  Dec(FDepth);
  if FDepth > 0 then
    Exit;
  if FStep.HasState then
    BringBack(FStep.State)
  else
    for I := FStep.Count - 1 downto 0 do
      with FStep.Edits[I] do
        PutBack(Sheet, Row, Old.Column, HadOld, Old);
  FAllChanged := False;
  if not FStep.HasState and (FStep.Count > 0) then
    Recalculate;
  FStep := Default(TUndoStep);
end;

procedure TSheetDocument.Changed;
begin
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

{ The only way in which edits change cells }
procedure TSheetDocument.WriteCell(Sheet, Row: Integer; const Cell: TSheetCell);
var
  Old: PSheetCell;
  Edit: TCellEdit;
  I: Integer;
begin
  Old := FBook[Sheet].Find(Row, Cell.Column);
  if (Old <> nil) and CompareCells(Old^, Cell) then
    Exit;
  { The table knows its columns by these texts, and Excel repairs a file where they differ }
  for I := 0 to High(FTables) do
    if (FTables[I].Sheet = Sheet) and not FNaming and (FTables[I].HeaderRows > 0) and
      (FTables[I].Area.Row = Row) and FTables[I].Area.Contains(Row, Cell.Column) and
      ((Old = nil) or (Old.Formula <> Cell.Formula) or not SameValue(Old.Value, Cell.Value))
      then
      raise ESheetEdit.Create('표 ' + FTables[I].Name + '의 머리글은 아직 바꿀 수 없습니다.');
  Edit.Sheet := Sheet;
  Edit.Row := Row;
  Edit.HadOld := Old <> nil;
  if Old <> nil then
    Edit.Old := Old^
  else
    Edit.Old := EmptyCell(Cell.Column, 0);
  Edit.HasNew := True;
  Edit.New := Cell;
  if not FStep.HasState then
  begin
    if FStep.Count = Length(FStep.Edits) then
      SetLength(FStep.Edits, FStep.Count * 2 + 8);
    FStep.Edits[FStep.Count] := Edit;
    Inc(FStep.Count);
  end;
  PutBack(Sheet, Row, Cell.Column, True, Cell);
end;

procedure TSheetDocument.PutBack(Sheet, Row, Column: Integer; Has: Boolean;
  const Cell: TSheetCell);
var
  Old: PSheetCell;
  WasFormula, IsSame: Boolean;
  At: Integer;
  Area: TCellArea;
  Target: TSheet;
begin
  Target := FBook[Sheet];
  Old := Target.Find(Row, Column);
  WasFormula := (Old <> nil) and (Old.Formula <> '');
  IsSame := (Old <> nil) and Has and (Old.Formula = Cell.Formula) and
    SameValue(Old.Value, Cell.Value);
  if IsSame then
  begin
    { Only its look changes }
    Target.Put(Row, Cell);
    Exit;
  end;
  { The cells that an array has filled go with its formula }
  At := Target.ArrayAt(Row, Column);
  if At >= 0 then
  begin
    Area := Target.State.Arrays[At].Area;
    if (Area.Row = Row) and (Area.Column = Column) then
      FBook.DropArray(Sheet, Row, Column)
    else
      AddPlace(FChangedCells, Sheet, Area.Row, Area.Column);
  end;
  if Has then
    Target.Put(Row, Cell)
  else
    Target.Drop(Row, Column);
  if WasFormula or (Has and (Cell.Formula <> '')) then
    FBook.FormulaChanged(Sheet, Row, Column);
  AddPlace(FChangedCells, Sheet, Row, Column);
end;

procedure TSheetDocument.SwapStep(var Step: TUndoStep; Undoing: Boolean);
var
  Current: TBookState;
  I: Integer;
begin
  FChangedCells := nil;
  FAllChanged := False;
  if Step.HasState then
  begin
    Current := KeepState;
    BringBack(Step.State);
    Step.State := Current;
    Exit;
  end;
  if Undoing then
  begin
    for I := High(Step.Edits) downto 0 do
      with Step.Edits[I] do
        PutBack(Sheet, Row, Old.Column, HadOld, Old);
  end
  else
    for I := 0 to High(Step.Edits) do
      with Step.Edits[I] do
        PutBack(Sheet, Row, New.Column, HasNew, New);
  Recalculate;
end;

procedure TSheetDocument.Undo(out Sheet: Integer; out Area: TCellArea);
var
  Step: TUndoStep;
begin
  if FUndo = nil then
    Exit;
  Step := FUndo[High(FUndo)];
  SetLength(FUndo, High(FUndo));
  SwapStep(Step, True);
  SetLength(FRedo, Length(FRedo) + 1);
  FRedo[High(FRedo)] := Step;
  SetLength(FRedoVersions, Length(FRedo));
  FRedoVersions[High(FRedoVersions)] := FVersion;
  FVersion := FVersions[High(FVersions)];
  SetLength(FVersions, High(FVersions));
  Sheet := Min(Step.Sheet, SheetCount - 1);
  Area := Step.Area;
  Changed;
  if (Step.Group <> 0) and (FUndo <> nil) and (FUndo[High(FUndo)].Group = Step.Group) then
    Undo(Sheet, Area);
end;

procedure TSheetDocument.BeginTexts(Sheet: Integer; const Area: TCellArea);
begin
  BeginEdit('입력', Sheet, Area, False);
end;

procedure TSheetDocument.EndTexts;
begin
  EndEdit;
end;

function TSheetDocument.StepMark: string;
begin
  Result := IntToStr(FVersion);
end;

procedure TSheetDocument.BeginGroup;
begin
  Inc(FLastGroup);
  FGroup := FLastGroup;
end;

procedure TSheetDocument.EndGroup;
begin
  FGroup := 0;
end;

procedure TSheetDocument.Redo(out Sheet: Integer; out Area: TCellArea);
var
  Step: TUndoStep;
begin
  if FRedo = nil then
    Exit;
  Step := FRedo[High(FRedo)];
  SetLength(FRedo, High(FRedo));
  SwapStep(Step, False);
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)] := Step;
  SetLength(FVersions, Length(FUndo));
  FVersions[High(FVersions)] := FVersion;
  FVersion := FRedoVersions[High(FRedoVersions)];
  SetLength(FRedoVersions, High(FRedoVersions));
  Sheet := Min(Step.Sheet, SheetCount - 1);
  Area := Step.Area;
  Changed;
  if (Step.Group <> 0) and (FRedo <> nil) and (FRedo[High(FRedo)].Group = Step.Group) then
    Redo(Sheet, Area);
end;

procedure TSheetDocument.NoteChange(Sheet: Integer; const Change: TSheetChange);
begin
  with FBook[Sheet] do
  begin
    SetLength(State.Changes, Length(State.Changes) + 1);
    State.Changes[High(State.Changes)] := Change;
  end;
end;

{ Saving }

procedure TSheetDocument.MarkSaved;
begin
  FSavedVersion := FVersion;
end;

function TSheetDocument.Save(NowUtc: TDateTime): TBytes;
var
  Kept: TPartTexts;
  Extra: TNamedBytesArray;
  I, Mark: Integer;
  Old, New: string;
  Cells, Spills, Touched, HasSpills: Boolean;
begin
  { Results that the file did not have are no reason to write it }
  if FVersion = 0 then
    Exit(FPackage.Save([], NowUtc));
  Kept := FPackage.Snapshot;
  try
    Extra := nil;
    HasSpills := False;
    Touched := Kept <> nil;
    for I := 0 to SheetCount - 1 do
      if FBook[I].State.IsWorksheet then
      begin
        HasCellChanges(FBook[I], Spills);
        HasSpills := HasSpills or Spills;
      end;
    Mark := 0;
    if HasSpills then
      Mark := FPackage.DynamicArrayMark;
    for I := 0 to SheetCount - 1 do
      if FBook[I].State.IsWorksheet then
      begin
        Cells := HasCellChanges(FBook[I], Spills);
        if not Cells and (FBook[I].State.Changes = nil) then
          Continue;
        Old := FPackage.Read(FBook[I].State.Part);
        New := WriteSheet(Old, FBook[I], Mark);
        if New = Old then
          Continue;
        Touched := True;
        SetLength(Extra, Length(Extra) + 1);
        Extra[High(Extra)] := NamedBytes(FBook[I].State.Part, New);
      end;
    if FStyles.Changed and Touched then
      FPackage.WriteStyles(FStyles.Serialize);
    if Touched then
    begin
      FPackage.DropCalcChain;
      FPackage.AskForCalculation;
    end;
    { Which sheet is shown is not a change on its own }
    if Touched then
      FPackage.SetActiveSheet(FActive);
    Result := FPackage.Save(Extra, NowUtc);
  finally
    FPackage.Restore(Kept);
  end;
end;

{ What cells show }

function TSheetDocument.CellLook(Sheet, Row, Column: Integer): TCellLook;
begin
  Result := FStyles.Look(FBook[Sheet].StyleAt(Row, Column));
end;

function TSheetDocument.Shown(Sheet, Row, Column: Integer): TFormattedValue;
var
  Cell: PSheetCell;
  Known: ^TKnownNumber;
  Bits: Int64;
  Pattern: string;
begin
  Result := Default(TFormattedValue);
  Cell := FBook[Sheet].Find(Row, Column);
  if (Cell = nil) or (Cell.Value.Kind = vkEmpty) then
    Exit;
  if (Cell.Value.Kind = vkNumber) and (Cell.Value.Num = 0) and
    not FBook[Sheet].State.ShowZeros then
    Exit;
  Pattern := FStyles.Look(Cell.Style).NumberFormat;
  if Cell.Value.Kind <> vkNumber then
    Exit(FormatSheetValue(Cell.Value, Pattern, FBook.Date1904));
  { Whenever the sheet moves, the same numbers are shown again. }
  Bits := 0;
  Move(Cell.Value.Num, Bits, SizeOf(Bits));
  Known := @FKnown[(Bits xor (Bits shr 13) xor (Bits shr 29) xor (Bits shr 43) xor
    Length(Pattern)) and High(FKnown)];
  if not Known.Used or (Known.Bits <> Bits) or (Known.Pattern <> Pattern) or
    (Known.Date1904 <> FBook.Date1904) then
  begin
    Known.Shown := FormatSheetValue(Cell.Value, Pattern, FBook.Date1904);
    Known.Used := True;
    Known.Bits := Bits;
    Known.Pattern := Pattern;
    Known.Date1904 := FBook.Date1904;
  end;
  Result := Known.Shown;
end;

function TSheetDocument.ShownText(Sheet, Row, Column: Integer; out HasColor: Boolean;
  out Color: LongWord): string;
var
  Value: TFormattedValue;
begin
  Value := Shown(Sheet, Row, Column);
  HasColor := Value.HasColor;
  Color := Value.Color;
  Result := Value.Text;
end;

function TSheetDocument.ShownText(Sheet, Row, Column: Integer): string;
var
  HasColor: Boolean;
  Color: LongWord;
begin
  Result := ShownText(Sheet, Row, Column, HasColor, Color);
end;

function TSheetDocument.EditText(Sheet, Row, Column: Integer): string;
var
  Cell: PSheetCell;
  Pattern, Known: string;
  Whole: Boolean;
  Number: Double;
begin
  Cell := FBook[Sheet].Find(Row, Column);
  if Cell = nil then
    Exit('');
  if Cell.Formula <> '' then
    Exit('=' + Cell.Formula);
  Result := '';
  case Cell.Value.Kind of
    vkNumber:
      begin
        Pattern := FStyles.Look(Cell.Style).NumberFormat;
        if IsDatePattern(Pattern) and (Cell.Value.Num >= 0) and (Cell.Value.Num < 2958466) then
        begin
          Whole := Frac(Cell.Value.Num) = 0;
          if Whole then
            Exit(FormatSheetValue(Cell.Value, 'yyyy-mm-dd', FBook.Date1904).Text);
          if Cell.Value.Num < 1 then
            Exit(FormatSheetValue(Cell.Value, 'hh:mm:ss', FBook.Date1904).Text);
          Exit(FormatSheetValue(Cell.Value, 'yyyy-mm-dd hh:mm:ss', FBook.Date1904).Text);
        end;
        if IsPercentPattern(Pattern) then
          Exit(LongText(Cell.Value.Num * 100) + '%');
        Result := LongText(Cell.Value.Num);
      end;
    vkText:
      begin
        Result := Cell.Value.Text;
        { A text that would be read as something else gets the sign for texts }
        if not IsTextPattern(FStyles.Look(Cell.Style).NumberFormat) then
        begin
          if (Result <> '') and ((Result[1] in ['=', '''']) or SameText(Result, 'TRUE') or
            SameText(Result, 'FALSE') or IsErrorName(UpperCase(Result)) or
            ParseNumberText(Result, False, Number, Known)) then
            Result := '''' + Result;
        end;
      end;
    vkLogical:
      Result := UpperCase(BoolToStr(Cell.Value.Num <> 0, True));
    vkError:
      Result := Cell.Value.Text;
  end;
end;

{ Typing }

{ Names of functions and places in capitals, as Excel writes them }
function TidyFormula(const Text: string): string;
var
  I, Start, Row, Column: Integer;
  Name: string;
begin
  Result := Text;
  I := 1;
  while I <= Length(Result) do
    case Result[I] of
      '"', '''':
        begin
          Start := I;
          repeat
            Inc(I);
          until (I > Length(Result)) or (Result[I] = Result[Start]);
          Inc(I);
        end;
      '[':
        begin
          Start := 0;
          repeat
            if Result[I] = '[' then
              Inc(Start)
            else if Result[I] = ']' then
              Dec(Start);
            Inc(I);
          until (Start = 0) or (I > Length(Result));
        end;
      'A'..'Z', 'a'..'z', '$', '_', #128..#255:
        begin
          Start := I;
          while (I <= Length(Result)) and (Result[I] in ['A'..'Z', 'a'..'z', '0'..'9', '$',
            '_', '.', #128..#255]) do
            Inc(I);
          Name := Copy(Result, Start, I - Start);
          if (I <= Length(Result)) and (Result[I] = '!') then
            Continue;
          if ((I <= Length(Result)) and (Result[I] = '(')) or SameText(Name, 'TRUE') or
            SameText(Name, 'FALSE') or ParseCell(Name, Row, Column) then
            Result := Copy(Result, 1, Start - 1) + UpperCase(Name) + Copy(Result, I, MaxInt);
        end;
      '0'..'9':
        while (I <= Length(Result)) and (Result[I] in ['0'..'9', '.', 'E', 'e']) do
          Inc(I);
    else
      Inc(I);
    end;
end;

procedure TSheetDocument.ReadEntry(const Text: string; var Cell: TSheetCell);
var
  Look: TCellLook;
  Pattern: string;
  Number: Double;
  Change: TStyleChange;
  WasArray: Boolean;
begin
  WasArray := (cmArray in Cell.Marks) and (Cell.Formula <> '');
  Cell.Marks := [cmContent];
  Cell.Formula := '';
  Cell.Value := EmptyValue;
  if Text = '' then
    Exit;
  Look := FStyles.Look(Cell.Style);
  if IsTextPattern(Look.NumberFormat) then
  begin
    Cell.Value := TextValue(Text);
    Exit;
  end;
  if Text[1] = '''' then
  begin
    Cell.Value := TextValue(Copy(Text, 2, MaxInt));
    Exit;
  end;
  if (Text[1] = '=') and (Length(Text) > 1) then
  begin
    Pattern := TidyFormula(Trim(Copy(Text, 2, MaxInt)));
    try
      ParseFormula(Pattern).Free;
    except
      on E: EFormulaError do
        raise ESheetEdit.Create(E.Message);
    end;
    Cell.Formula := Pattern;
    Include(Cell.Marks, cmStale);
    if WasArray or SpillsFormula(Pattern) then
      Include(Cell.Marks, cmArray);
    Exit;
  end;
  if SameText(Text, 'TRUE') or SameText(Text, 'FALSE') then
    Cell.Value := LogicalValue(SameText(Text, 'TRUE'))
  else if IsErrorName(UpperCase(Text)) then
    Cell.Value := ErrorValue(UpperCase(Text))
  else if ParseNumberText(Text, FBook.Date1904, Number, Pattern) then
  begin
    if IsPercentPattern(Look.NumberFormat) and (Pos('%', Text) = 0) then
      Number := Number / 100;
    Cell.Value := NumberValue(Number);
    if (Pattern <> '') and (Look.NumberFormat = GeneralFormat) then
    begin
      Change.Clear;
      Change.Fields := [sfNumberFormat];
      Change.NumberFormat := Pattern;
      Cell.Style := FStyles.Resolve(Cell.Style, Change);
    end;
  end
  else
    Cell.Value := TextValue(Text);
end;

{ The parts of an old array formula cannot be changed one by one }
procedure TSheetDocument.CheckArrays(Sheet: Integer; const Area: TCellArea);
var
  I: Integer;
begin
  with FBook[Sheet] do
    for I := 0 to High(State.Arrays) do
      if not State.Arrays[I].Dynamic and not State.Arrays[I].Area.IsCell and
        State.Arrays[I].Area.Overlaps(Area) then
        raise ESheetEdit.Create('배열의 일부는 바꿀 수 없습니다.');
end;

procedure TSheetDocument.SetText(Sheet, Row, Column: Integer; const Text: string);
var
  Area: TCellArea;
begin
  FBook[Sheet].MergeAt(Row, Column, Area);
  SetTexts(Sheet, CellArea(Area.Row, Area.Column, Area.Row, Area.Column), Text);
end;

procedure TSheetDocument.SetTexts(Sheet: Integer; const Area: TCellArea; const Text: string);
var
  Row, Column: Integer;
  Cell: TSheetCell;
  Merged, Part: TCellArea;
begin
  Part := LimitArea(Sheet, Area);
  CheckArrays(Sheet, Part);
  BeginEdit('입력', Sheet, Area, False);
  try
    for Row := Part.Row to Part.LastRow do
      for Column := Part.Column to Part.LastColumn do
      begin
        if FBook[Sheet].MergeAt(Row, Column, Merged) and ((Merged.Row <> Row) or
          (Merged.Column <> Column)) then
          Continue;
        Cell := FBook[Sheet].CellAt(Row, Column);
        ReadEntry(Text, Cell);
        { The references go along, as when the formula is copied }
        if Cell.Formula <> '' then
          Cell.Formula := MoveFormula(Cell.Formula, Row - Part.Row, Column - Part.Column);
        WriteCell(Sheet, Row, Cell);
      end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

{ Of whole columns and rows only the used part is written, and a little more }
function TSheetDocument.LimitArea(Sheet: Integer; const Area: TCellArea): TCellArea;
var
  Used: TCellArea;
begin
  Result := Area;
  Used := FBook[Sheet].UsedArea;
  if Area.LastRow - Area.Row >= 100000 then
    Result.LastRow := Max(Area.Row, Min(Area.LastRow, Max(Used.LastRow, 99)));
  if Area.LastColumn - Area.Column >= 1000 then
    Result.LastColumn := Max(Area.Column, Min(Area.LastColumn, Max(Used.LastColumn, 25)));
end;

procedure TSheetDocument.ClearContents(Sheet: Integer; const Areas: TCellAreas);
var
  I, Row, At: Integer;
  Cell: TSheetCell;
begin
  if Areas = nil then
    Exit;
  for I := 0 to High(Areas) do
    CheckArrays(Sheet, Areas[I]);
  BeginEdit('지우기', Sheet, Areas[0], False);
  try
    for I := 0 to High(Areas) do
      for Row := Areas[I].Row to Min(Areas[I].LastRow, FBook[Sheet].RowCount - 1) do
        for At := High(FBook[Sheet].State.Rows[Row].Cells) downto 0 do
        begin
          Cell := FBook[Sheet].State.Rows[Row].Cells[At];
          if (Cell.Column < Areas[I].Column) or (Cell.Column > Areas[I].LastColumn) then
            Continue;
          { What an array fills goes with its formula }
          if ((Cell.Value.Kind = vkEmpty) and (Cell.Formula = '')) or
            (cmSpilled in Cell.Marks) then
            Continue;
          Cell.Value := EmptyValue;
          Cell.Formula := '';
          Cell.Marks := [cmContent];
          WriteCell(Sheet, Row, Cell);
        end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

{ Looks }

procedure TSheetDocument.StyleCell(Sheet, Row, Column: Integer; const Change: TStyleChange);
var
  Cell: TSheetCell;
  Style: Integer;
begin
  Cell := FBook[Sheet].CellAt(Row, Column);
  Style := FStyles.Resolve(Cell.Style, Change);
  if Style = Cell.Style then
    Exit;
  Cell.Style := Style;
  Include(Cell.Marks, cmStyle);
  WriteCell(Sheet, Row, Cell);
end;

procedure TSheetDocument.SetStyle(Sheet: Integer; const Areas: TCellAreas;
  const Change: TStyleChange);
var
  I, Row, Column: Integer;
  Area: TCellArea;
begin
  if Areas = nil then
    Exit;
  BeginEdit('서식', Sheet, Areas[0], False);
  try
    for I := 0 to High(Areas) do
    begin
      Area := LimitArea(Sheet, Areas[I]);
      for Row := Area.Row to Area.LastRow do
        for Column := Area.Column to Area.LastColumn do
          StyleCell(Sheet, Row, Column, Change);
    end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.ClearFormats(Sheet: Integer; const Areas: TCellAreas);
var
  I, Row, At: Integer;
  Cell: TSheetCell;
begin
  if Areas = nil then
    Exit;
  BeginEdit('서식 지우기', Sheet, Areas[0], False);
  try
    for I := 0 to High(Areas) do
      for Row := Areas[I].Row to Min(Areas[I].LastRow, FBook[Sheet].RowCount - 1) do
        for At := 0 to High(FBook[Sheet].State.Rows[Row].Cells) do
        begin
          Cell := FBook[Sheet].State.Rows[Row].Cells[At];
          if (Cell.Column < Areas[I].Column) or (Cell.Column > Areas[I].LastColumn) or
            (Cell.Style = 0) then
            Continue;
          Cell.Style := 0;
          Include(Cell.Marks, cmStyle);
          WriteCell(Sheet, Row, Cell);
        end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.SetBorders(Sheet: Integer; const Areas: TCellAreas;
  Kind: TBorderKind; const Line: TSheetLine);
var
  I, Row, Column: Integer;
  Area: TCellArea;
  Change: TStyleChange;

  procedure Draw(Field: TStyleField; Edge: TSheetEdge; Outer: Boolean);
  begin
    case Kind of
      bkOutline:
        if not Outer then
          Exit;
      bkInside:
        if Outer then
          Exit;
      bkLeft, bkRight, bkTop, bkBottom:
        if not Outer or (Ord(Kind) - Ord(bkLeft) <> Ord(Edge) - Ord(seLeft)) then
          Exit;
    end;
    Include(Change.Fields, Field);
    Change.Lines[Edge] := Line;
    if Kind = bkNone then
      Change.Lines[Edge] := SheetLine('', NoSheetColor);
  end;

begin
  if Areas = nil then
    Exit;
  BeginEdit('테두리', Sheet, Areas[0], False);
  try
    for I := 0 to High(Areas) do
    begin
      Area := LimitArea(Sheet, Areas[I]);
      for Row := Area.Row to Area.LastRow do
        for Column := Area.Column to Area.LastColumn do
        begin
          Change.Clear;
          Draw(sfLeft, seLeft, Column = Area.Column);
          Draw(sfRight, seRight, Column = Area.LastColumn);
          Draw(sfTop, seTop, Row = Area.Row);
          Draw(sfBottom, seBottom, Row = Area.LastRow);
          if Change.Fields <> [] then
            StyleCell(Sheet, Row, Column, Change);
        end;
    end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

{ A format that shows as many places as the number has now }
function PatternOfNumber(Value: Double): string;
var
  Shown: string;
begin
  Shown := GeneralText(Value);
  Result := '0';
  if (Pos('.', Shown) > 0) and (Pos('E', Shown) = 0) then
    Result := '0.' + StringOfChar('0', Length(Shown) - Pos('.', Shown));
end;

procedure TSheetDocument.ChangeDecimals(Sheet: Integer; const Areas: TCellAreas;
  Change: Integer);
var
  I, Row, At: Integer;
  Style: TStyleChange;
  Cell: TSheetCell;
begin
  if Areas = nil then
    Exit;
  BeginEdit('소수 자릿수', Sheet, Areas[0], False);
  try
    for I := 0 to High(Areas) do
      for Row := Areas[I].Row to Min(Areas[I].LastRow, FBook[Sheet].RowCount - 1) do
        for At := 0 to High(FBook[Sheet].State.Rows[Row].Cells) do
        begin
          Cell := FBook[Sheet].State.Rows[Row].Cells[At];
          if (Cell.Column < Areas[I].Column) or (Cell.Column > Areas[I].LastColumn) or
            (Cell.Value.Kind <> vkNumber) then
            Continue;
          Style.Clear;
          Style.Fields := [sfNumberFormat];
          Style.NumberFormat := FStyles.Look(Cell.Style).NumberFormat;
          if Style.NumberFormat = GeneralFormat then
            Style.NumberFormat := PatternOfNumber(Cell.Value.Num);
          Style.NumberFormat := WithDecimals(Style.NumberFormat, Change);
          StyleCell(Sheet, Row, Cell.Column, Style);
        end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

{ Rows and columns }

procedure TSheetDocument.CheckLines(Sheet: Integer; const Shift: TLineShift);
var
  Names, Tables: TPartNames;
  Area, Taken: TCellArea;
  Name, Text: string;
  Reader: TTagReader;
  I, Headers, Totals, Limit, Last, First: Integer;
  Hit: Boolean;
begin
  with FBook[Sheet] do
  begin
    if not State.IsWorksheet then
      raise ESheetEdit.Create('이 시트에는 셀이 없습니다.');
    Limit := MaxSheetRows;
    Last := RowCount;
    if Shift.Axis = saColumn then
    begin
      Limit := MaxSheetColumns;
      Last := State.Width;
    end;
    if (Shift.Count > 0) and (Shift.Index < Last) and (Last + Shift.Count > Limit) then
      raise ESheetEdit.Create('시트 끝에 있는 내용이 밀려나서 넣을 수 없습니다.');
    for I := 0 to High(State.Arrays) do
    begin
      Area := State.Arrays[I].Area;
      if State.Arrays[I].Dynamic or Area.IsCell then
        Continue;
      First := Area.Row;
      Last := Area.LastRow;
      if Shift.Axis = saColumn then
      begin
        First := Area.Column;
        Last := Area.LastColumn;
      end;
      if Shift.Count > 0 then
        Hit := (Shift.Index > First) and (Shift.Index <= Last)
      else
        Hit := (Shift.Index <= Last) and (Shift.Index - Shift.Count - 1 >= First) and
          not ((Shift.Index <= First) and (Shift.Index - Shift.Count - 1 >= Last));
      if Hit then
        raise ESheetEdit.Create('배열의 일부는 바꿀 수 없습니다.');
    end;
  end;
  if FPackage.Related(FBook[Sheet].State.Part, 'pivotTable') <> nil then
    raise ESheetEdit.Create('피벗 테이블이 있는 시트에서는 아직 행과 열을 넣거나 뺄 수 없습니다.');
  Names := FPackage.PartsLike('xl/pivotCache/pivotCacheDefinition', '.xml');
  for I := 0 to High(Names) do
  begin
    Reader.Init(FPackage.Read(Names[I]));
    while Reader.Next do
      if (Reader.Name = 'worksheetSource') and SameSheetName(Reader.Attribute('sheet'),
        FBook[Sheet].State.Name) then
        raise ESheetEdit.Create(
          '피벗 테이블이 이 시트를 읽고 있어서 아직 행과 열을 넣거나 뺄 수 없습니다.');
  end;
  if (Shift.Axis <> saRow) or (Shift.Count > 0) then
  begin
    if Shift.Count > 0 then
      Exit;
    { A table that loses all of its columns goes away, which this program cannot do yet }
    Tables := FPackage.Related(FBook[Sheet].State.Part, 'table');
    for I := 0 to High(Tables) do
      if TableArea(FPackage.Read(Tables[I]), Area, Name, Headers, Totals) and
        (Shift.Index <= Area.Column) and (Shift.Index - Shift.Count > Area.LastColumn) then
        raise ESheetEdit.Create('표 ' + Name + '의 열을 모두 지울 수는 없습니다.');
    Exit;
  end;
  Tables := FPackage.Related(FBook[Sheet].State.Part, 'table');
  Taken := CellArea(Shift.Index, 0, Shift.Index - Shift.Count - 1, MaxSheetColumns - 1);
  for I := 0 to High(Tables) do
  begin
    Text := FPackage.Read(Tables[I]);
    if not TableArea(Text, Area, Name, Headers, Totals) or not Taken.Overlaps(Area) then
      Continue;
    if (Headers > 0) and (Taken.Row <= Area.Row) then
      raise ESheetEdit.Create('표 ' + Name + '의 머리글 행은 지울 수 없습니다.');
    if (Totals > 0) and (Taken.LastRow >= Area.LastRow) then
      raise ESheetEdit.Create('표 ' + Name + '의 요약 행은 지울 수 없습니다.');
    if (Taken.Row <= Area.Row + Headers) and (Taken.LastRow >= Area.LastRow - Totals) then
      raise ESheetEdit.Create('표 ' + Name + '의 데이터 행을 모두 지울 수는 없습니다.');
  end;
end;

{ The parts beside the sheet that name its cells }
procedure TSheetDocument.MoveParts(Sheet: Integer; const Shift: TLineShift);
var
  Part, SheetName: string;
  Added: TAddedTableColumns;
  Names: TPartNames;
  I, J: Integer;
  Cell: TSheetCell;

  procedure Update(const Name, Text: string);
  begin
    if Text <> FPackage.Read(Name) then
      FPackage.Write(Name, Text);
  end;

begin
  Part := FBook[Sheet].State.Part;
  SheetName := FBook[Sheet].State.Name;
  Update(FPackage.WorkbookPart, ShiftFormulaElements(FPackage.Read(FPackage.WorkbookPart),
    'definedName', SheetName, Shift));
  Names := FPackage.PartsLike('xl/charts/chart', '.xml');
  for I := 0 to High(Names) do
    Update(Names[I], ShiftFormulaElements(FPackage.Read(Names[I]), 'c:f', SheetName, Shift));
  Names := FPackage.Related(Part, 'drawing');
  for I := 0 to High(Names) do
    Update(Names[I], ShiftAnchors(FPackage.Read(Names[I]), Shift));
  Names := FPackage.Related(Part, 'comments');
  for I := 0 to High(Names) do
    Update(Names[I], ShiftComments(FPackage.Read(Names[I]), 'comment', Shift));
  Names := FPackage.Related(Part, 'threadedComment');
  for I := 0 to High(Names) do
    Update(Names[I], ShiftComments(FPackage.Read(Names[I]), 'threadedComment', Shift));
  Names := FPackage.Related(Part, 'vmlDrawing');
  for I := 0 to High(Names) do
    Update(Names[I], ShiftVml(FPackage.Read(Names[I]), Shift));
  Names := FPackage.Related(Part, 'table');
  for I := 0 to High(Names) do
  begin
    Update(Names[I], ShiftTable(FPackage.Read(Names[I]), Shift, Added));
    { The names of new columns stand in the heading }
    for J := 0 to High(Added) do
    begin
      Cell := FBook[Sheet].CellAt(Added[J].HeaderRow, Added[J].Column);
      Cell.Value := TextValue(Added[J].Name);
      Cell.Marks := Cell.Marks + [cmContent];
      FNaming := True;
      try
        WriteCell(Sheet, Added[J].HeaderRow, Cell);
      finally
        FNaming := False;
      end;
    end;
  end;
end;

procedure TSheetDocument.MoveFormulas(Sheet: Integer; const Shift: TLineShift);
var
  I, Row, At: Integer;
  Name, Moved: string;
  Cells: TSheetCells;
  Change: TSheetChange;
begin
  Name := FBook[Sheet].State.Name;
  Change := Default(TSheetChange);
  Change.Name := Name;
  Change.Op := ShiftOp(Shift.Axis, Shift.Index, Shift.Count);
  for I := 0 to SheetCount - 1 do
    with FBook[I] do
    begin
      if not State.IsWorksheet then
        Continue;
      Change.Kind := scOtherShift;
      if I = Sheet then
        Change.Kind := scStructure;
      NoteChange(I, Change);
      for Row := 0 to RowCount - 1 do
      begin
        Cells := nil;
        for At := 0 to High(State.Rows[Row].Cells) do
        begin
          if State.Rows[Row].Cells[At].Formula = '' then
            Continue;
          Moved := ShiftFormula(State.Rows[Row].Cells[At].Formula, Name, Shift, I = Sheet);
          if Moved = State.Rows[Row].Cells[At].Formula then
            Continue;
          if Cells = nil then
          begin
            Cells := Copy(State.Rows[Row].Cells);
            State.Rows[Row].Cells := Cells;
          end;
          Cells[At].Formula := Moved;
        end;
      end;
    end;
end;

procedure TSheetDocument.InsertLines(Sheet: Integer; Axis: TSheetAxis; Index,
  Count: Integer);
var
  Shift: TLineShift;
  Area: TCellArea;
begin
  Shift := LineShift(Axis, Index, Count);
  CheckLines(Sheet, Shift);
  Area := CellArea(0, Index, MaxSheetRows - 1, Index + Abs(Count) - 1);
  if Axis = saRow then
    Area := CellArea(Index, 0, Index + Abs(Count) - 1, MaxSheetColumns - 1);
  if Count > 0 then
    BeginEdit('넣기', Sheet, Area, True)
  else
    BeginEdit('삭제', Sheet, Area, True);
  try
    FBook[Sheet].ShiftLines(Shift);
    MoveFormulas(Sheet, Shift);
    MoveParts(Sheet, Shift);
    FBook.Invalidate;
    ReadNames;
    ReadTables;
    { What reads the moved cells can have another result now }
    if Axis = saRow then
      Area.LastRow := MaxSheetRows - 1
    else
      Area.LastColumn := MaxSheetColumns - 1;
    if Count < 0 then
      FAllChanged := True
    else
      FBook.CalculateRegion(Sheet, Area);
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.DeleteLines(Sheet: Integer; Axis: TSheetAxis; Index,
  Count: Integer);
begin
  InsertLines(Sheet, Axis, Index, -Count);
end;

procedure TSheetDocument.UnmergeCells(Sheet: Integer; const Area: TCellArea);
var
  I: Integer;
  Change: TSheetChange;
  Left: TCellAreas;
  Found: Boolean;
begin
  Found := False;
  for I := 0 to High(FBook[Sheet].State.Merges) do
    Found := Found or FBook[Sheet].State.Merges[I].Overlaps(Area);
  if not Found then
    Exit;
  BeginEdit('셀 병합 해제', Sheet, Area, True);
  try
    Left := nil;
    for I := 0 to High(FBook[Sheet].State.Merges) do
      if FBook[Sheet].State.Merges[I].Overlaps(Area) then
      begin
        Change := Default(TSheetChange);
        Change.Kind := scStructure;
        Change.Name := FBook[Sheet].State.Name;
        Change.Op := MergeOp(FBook[Sheet].State.Merges[I], False);
        NoteChange(Sheet, Change);
      end
      else
      begin
        SetLength(Left, Length(Left) + 1);
        Left[High(Left)] := FBook[Sheet].State.Merges[I];
      end;
    FBook[Sheet].State.Merges := Left;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.MergeCells(Sheet: Integer; const Area: TCellArea; Center: Boolean);
var
  Row, At: Integer;
  Cell: TSheetCell;
  Change: TSheetChange;
  Style: TStyleChange;
begin
  if Area.IsCell then
    Exit;
  CheckArrays(Sheet, Area);
  for Row := 0 to High(FTables) do
    if (FTables[Row].Sheet = Sheet) and FTables[Row].Area.Overlaps(Area) then
      raise ESheetEdit.Create('표 ' + FTables[Row].Name + ' 안의 셀은 병합할 수 없습니다.');
  BeginEdit('셀 병합', Sheet, Area, True);
  try
    UnmergeCells(Sheet, Area);
    { Only the first cell keeps what is in it }
    for Row := Area.Row to Min(Area.LastRow, FBook[Sheet].RowCount - 1) do
      for At := High(FBook[Sheet].State.Rows[Row].Cells) downto 0 do
      begin
        Cell := FBook[Sheet].State.Rows[Row].Cells[At];
        if not Area.Contains(Row, Cell.Column) or ((Row = Area.Row) and
          (Cell.Column = Area.Column)) or ((Cell.Value.Kind = vkEmpty) and
          (Cell.Formula = '')) then
          Continue;
        Cell.Value := EmptyValue;
        Cell.Formula := '';
        Cell.Marks := [cmContent];
        WriteCell(Sheet, Row, Cell);
      end;
    if Center then
    begin
      Style.Clear;
      Style.Fields := [sfHorizontal];
      Style.Horizontal := 'center';
      StyleCell(Sheet, Area.Row, Area.Column, Style);
    end;
    with FBook[Sheet] do
    begin
      SetLength(State.Merges, Length(State.Merges) + 1);
      State.Merges[High(State.Merges)] := Area;
    end;
    Change := Default(TSheetChange);
    Change.Kind := scStructure;
    Change.Name := FBook[Sheet].State.Name;
    Change.Op := MergeOp(Area, True);
    NoteChange(Sheet, Change);
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.SetSize(Sheet: Integer; Axis: TSheetAxis; First, Last: Integer;
  Size: Double);
var
  Change: TSheetChange;
  Area: TCellArea;
begin
  Area := LimitArea(Sheet, CellArea(First, First, Last, Last));
  if Axis = saRow then
    Last := Area.LastRow;
  BeginEdit('크기', Sheet, CellArea(First, First, First, First), True);
  try
    if Axis = saRow then
      FBook[Sheet].SetRowHeight(First, Last, Size)
    else
      FBook[Sheet].SetColumnWidth(First, Last, Size);
    Change := Default(TSheetChange);
    Change.Kind := scStructure;
    Change.Name := FBook[Sheet].State.Name;
    Change.Op := SizeOp(Axis, First, Last, Size);
    NoteChange(Sheet, Change);
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.SetHidden(Sheet: Integer; Axis: TSheetAxis; First, Last: Integer;
  Hidden: Boolean);
var
  Change: TSheetChange;
begin
  if (Axis = saRow) and not Hidden then
    { Rows that were never touched are not hidden }
    Last := Max(First, Min(Last, FBook[Sheet].RowCount - 1));
  if (Axis = saRow) and (Last - First > 100000) then
    raise ESheetEdit.Create('한 번에 숨기기에는 행이 너무 많습니다.');
  BeginEdit('숨기기', Sheet, CellArea(First, First, First, First), True);
  try
    FBook[Sheet].HideLines(Axis, First, Last, Hidden);
    Change := Default(TSheetChange);
    Change.Kind := scStructure;
    Change.Name := FBook[Sheet].State.Name;
    Change.Op := HiddenOp(Axis, First, Last, Hidden);
    NoteChange(Sheet, Change);
    { SUBTOTAL leaves out hidden rows }
    if Axis = saRow then
      FBook.CalculateRegion(Sheet, CellArea(First, 0, Last, MaxSheetColumns - 1));
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.Freeze(Sheet, Rows, Columns: Integer);
var
  Change: TSheetChange;
begin
  if (FBook[Sheet].State.FrozenRows = Rows) and
    (FBook[Sheet].State.FrozenColumns = Columns) then
    Exit;
  BeginEdit('틀 고정', Sheet, CellArea(Rows, Columns, Rows, Columns), True);
  FBook[Sheet].State.FrozenRows := Rows;
  FBook[Sheet].State.FrozenColumns := Columns;
  Change := Default(TSheetChange);
  Change.Kind := scFreeze;
  Change.Rows := Rows;
  Change.Columns := Columns;
  NoteChange(Sheet, Change);
  EndEdit;
end;

{ Copying }

function TSheetDocument.CopyBlock(Sheet: Integer; const Area: TCellArea): TCellBlock;
var
  Part: TCellArea;
  Row, Column, I: Integer;
begin
  Part := Area;
  if Area.LastRow - Area.Row >= 100000 then
    Part.LastRow := Max(Area.Row, Min(Area.LastRow, FBook[Sheet].UsedArea.LastRow));
  if Area.LastColumn - Area.Column >= 1000 then
    Part.LastColumn := Max(Area.Column, Min(Area.LastColumn,
      FBook[Sheet].UsedArea.LastColumn));
  Result := Default(TCellBlock);
  Result.Sheet := Sheet;
  Result.Row := Part.Row;
  Result.Column := Part.Column;
  Result.Rows := Part.LastRow - Part.Row + 1;
  Result.Columns := Part.LastColumn - Part.Column + 1;
  SetLength(Result.Cells, Result.Rows * Result.Columns);
  for Row := 0 to Result.Rows - 1 do
    for Column := 0 to Result.Columns - 1 do
      Result.Cells[Row * Result.Columns + Column] := FBook[Sheet].CellAt(Part.Row + Row,
        Part.Column + Column);
  for I := 0 to High(FBook[Sheet].State.Merges) do
    with FBook[Sheet].State.Merges[I] do
      if Part.Contains(Row, Column) and Part.Contains(LastRow, LastColumn) then
      begin
        SetLength(Result.Merges, Length(Result.Merges) + 1);
        Result.Merges[High(Result.Merges)] := CellArea(Row - Part.Row, Column - Part.Column,
          LastRow - Part.Row, LastColumn - Part.Column);
      end;
end;

function TSheetDocument.PasteBlock(Sheet: Integer; const Target: TCellArea;
  const Block: TCellBlock; Kind: TPasteKind): TCellArea;
var
  Row, Column, I, Down, Across, Height, Width: Integer;
  Cell, Given: TSheetCell;
  Old: TCellArea;
  Change: TStyleChange;

  function Follow(const Formula: string; Home, NewHome: Integer): string;
  begin
    Result := FollowCells(Formula, FBook[Home].State.Name, FBook[NewHome].State.Name,
      FBook[Block.Sheet].State.Name, FBook[Sheet].State.Name, Old, Target.Row - Block.Row,
      Target.Column - Block.Column);
  end;

  { The formulas that stay read the cells at their new place }
  procedure FollowAll;
  var
    S, R, C: Integer;
    Reader: TSheetCell;
    Moved: string;
  begin
    for S := 0 to SheetCount - 1 do
      for R := 0 to FBook[S].RowCount - 1 do
        for C := 0 to High(FBook[S].State.Rows[R].Cells) do
        begin
          Reader := FBook[S].State.Rows[R].Cells[C];
          if (Reader.Formula = '') or (S = Sheet) and Result.Contains(R, Reader.Column) then
            Continue;
          Moved := Follow(Reader.Formula, S, S);
          if Moved = Reader.Formula then
            Continue;
          CheckArrays(S, CellArea(R, Reader.Column, R, Reader.Column));
          Reader.Formula := Moved;
          Reader.Marks := Reader.Marks * [cmArray, cmUnknown, cmStyle] + [cmContent, cmStale];
          WriteCell(S, R, Reader);
        end;
  end;

begin
  if Block.Cells = nil then
    Exit(Target);
  Height := Target.LastRow - Target.Row + 1;
  Width := Target.LastColumn - Target.Column + 1;
  Down := 1;
  Across := 1;
  if not Block.Cut and (Height mod Block.Rows = 0) and (Width mod Block.Columns = 0) and
    (Int64(Height) * Width <= 1000000) then
  begin
    Down := Height div Block.Rows;
    Across := Width div Block.Columns;
  end;
  Result := CellArea(Target.Row, Target.Column, Target.Row + Down * Block.Rows - 1,
    Target.Column + Across * Block.Columns - 1);
  if (Result.LastRow >= MaxSheetRows) or (Result.LastColumn >= MaxSheetColumns) then
    raise ESheetEdit.Create('붙여 넣을 자리가 시트를 벗어납니다.');
  CheckArrays(Sheet, Result);
  Old := CellArea(Block.Row, Block.Column, Block.Row + Block.Rows - 1, Block.Column +
    Block.Columns - 1);
  if Block.Cut then
    CheckArrays(Block.Sheet, Old);
  BeginEdit('붙여넣기', Sheet, Result, (Kind = pkAll) and (Block.Merges <> nil));
  try
    if Block.Cut then
      for Row := Old.Row to Old.LastRow do
        for Column := Old.Column to Old.LastColumn do
          if FBook[Block.Sheet].Find(Row, Column) <> nil then
          begin
            Cell := EmptyCell(Column, 0);
            Cell.Marks := [cmContent, cmStyle];
            WriteCell(Block.Sheet, Row, Cell);
          end;
    for Row := 0 to Down * Block.Rows - 1 do
      for Column := 0 to Across * Block.Columns - 1 do
      begin
        Given := Block.Cells[Row mod Block.Rows * Block.Columns + Column mod Block.Columns];
        Cell := FBook[Sheet].CellAt(Result.Row + Row, Result.Column + Column);
        if Kind <> pkFormats then
        begin
          Cell.Value := Given.Value;
          Cell.Formula := '';
          Cell.Marks := [cmContent];
          if (Kind = pkAll) and (Given.Formula <> '') then
          begin
            Cell.Formula := Given.Formula;
            Cell.Marks := Cell.Marks + [cmStale] + Given.Marks * [cmArray, cmUnknown];
            if Block.Cut then
              Cell.Formula := Follow(Given.Formula, Block.Sheet, Sheet)
            else
              Cell.Formula := MoveFormula(Given.Formula, Result.Row + Row - Block.Row - Row mod
                Block.Rows, Result.Column + Column - Block.Column - Column mod Block.Columns);
          end
          else if (Kind = pkAll) and (cmSpilled in Given.Marks) then
            { The formula fills it again }
            Cell.Value := EmptyValue;
        end;
        if Kind <> pkValues then
        begin
          Cell.Style := Given.Style;
          Include(Cell.Marks, cmStyle);
        end
        else if (Given.Value.Kind = vkNumber) and
          (FStyles.Look(Cell.Style).NumberFormat = GeneralFormat) and
          IsDatePattern(FStyles.Look(Given.Style).NumberFormat) then
        begin
          { A date without its format would be a bare number }
          Change.Clear;
          Change.Fields := [sfNumberFormat];
          Change.NumberFormat := FStyles.Look(Given.Style).NumberFormat;
          Cell.Style := FStyles.Resolve(Cell.Style, Change);
        end;
        if IsBare(Cell) and (FBook[Sheet].Find(Result.Row + Row, Result.Column +
          Column) = nil) then
          Continue;
        WriteCell(Sheet, Result.Row + Row, Cell);
      end;
    if Block.Cut and (Kind = pkAll) then
      FollowAll;
    if (Kind = pkAll) and (Block.Merges <> nil) then
    begin
      if Block.Cut then
        UnmergeCells(Block.Sheet, Old);
      for Row := 0 to Down - 1 do
        for Column := 0 to Across - 1 do
          for I := 0 to High(Block.Merges) do
            with Block.Merges[I] do
              MergeCells(Sheet, CellArea(Result.Row + Row * Block.Rows + Block.Merges[I].Row,
                Result.Column + Column * Block.Columns + Block.Merges[I].Column, Result.Row +
                Row * Block.Rows + LastRow, Result.Column + Column * Block.Columns +
                LastColumn), False);
    end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

function TSheetDocument.PasteText(Sheet, Row, Column: Integer; const Text: string):
  TCellArea;
var
  I, R, C: Integer;
  Field: string;
  Cell: TSheetCell;
  Quoted, Any: Boolean;

  procedure Finish;
  begin
    if (R >= MaxSheetRows) or (C >= MaxSheetColumns) then
      raise ESheetEdit.Create('붙여 넣을 자리가 시트를 벗어납니다.');
    CheckArrays(Sheet, CellArea(R, C, R, C));
    Cell := FBook[Sheet].CellAt(R, C);
    try
      ReadEntry(Field, Cell);
    except
      on ESheetEdit do
      begin
        { A text that only looks like a formula }
        Cell.Marks := [cmContent];
        Cell.Formula := '';
        Cell.Value := TextValue(Field);
      end;
    end;
    WriteCell(Sheet, R, Cell);
    Result.LastRow := Max(Result.LastRow, R);
    Result.LastColumn := Max(Result.LastColumn, C);
    Field := '';
    Any := False;
  end;

begin
  Result := CellArea(Row, Column, Row, Column);
  if Text = '' then
    Exit;
  BeginEdit('붙여넣기', Sheet, Result, False);
  try
    R := Row;
    C := Column;
    Field := '';
    Quoted := False;
    Any := False;
    I := 1;
    while I <= Length(Text) do
    begin
      if Quoted then
      begin
        if (Text[I] = '"') and (I < Length(Text)) and (Text[I + 1] = '"') then
        begin
          Field := Field + '"';
          Inc(I);
        end
        else if Text[I] = '"' then
          Quoted := False
        else if Text[I] <> #13 then
          Field := Field + Text[I];
      end
      else
        case Text[I] of
          #9:
            begin
              Finish;
              Inc(C);
              Any := True;
            end;
          #10:
            begin
              Finish;
              Inc(R);
              C := Column;
            end;
          #13:
            if (I = Length(Text)) or (Text[I + 1] <> #10) then
            begin
              Finish;
              Inc(R);
              C := Column;
            end;
          '"':
            if (Field = '') and (Pos('"', Copy(Text, I + 1, MaxInt)) > 0) then
              Quoted := True
            else
              Field := Field + '"';
        else
          Field := Field + Text[I];
        end;
      Inc(I);
    end;
    { A line end at the end of the text starts no new row }
    if (Field <> '') or Any then
      Finish;
    FStep.Area := Result;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

function TSheetDocument.AreaText(Sheet: Integer; const Area: TCellArea): string;
var
  Row, Column: Integer;
  Text: string;
  Part, Used: TCellArea;
  Output: TTextOut;
begin
  Part := Area;
  Used := FBook[Sheet].UsedArea;
  if Area.LastRow - Area.Row >= 100000 then
    Part.LastRow := Max(Area.Row, Min(Area.LastRow, Used.LastRow));
  if Area.LastColumn - Area.Column >= 1000 then
    Part.LastColumn := Max(Area.Column, Min(Area.LastColumn, Used.LastColumn));
  Output.Init(1024);
  for Row := Part.Row to Part.LastRow do
  begin
    for Column := Part.Column to Part.LastColumn do
    begin
      if Column > Part.Column then
        Output.Add(#9);
      Text := ShownText(Sheet, Row, Column);
      if (Pos(#9, Text) > 0) or (Pos(#10, Text) > 0) or StartsStr('"', Text) then
        Text := '"' + StringReplace(Text, '"', '""', [rfReplaceAll]) + '"';
      Output.Add(Text);
    end;
    if Row < Part.LastRow then
      Output.Add(#10);
  end;
  Result := Output.Text;
end;

{ Filling }

type
  { What a row of cells goes on with }
  TSeries = record
    Values: array of Double;
    Step: Double;
    { Texts with a number at the end, or names of days }
    Before, After: string;
    Cycle: Integer;
    Known: Boolean;
  end;

const
  DayNames: array[0..6] of string = ('월', '화', '수', '목', '금', '토', '일');

function DayIndex(const Text: string; out Tail: string): Integer;
begin
  Tail := '';
  if EndsStr('요일', Text) then
    Tail := '요일';
  for Result := 0 to 6 do
    if Text = DayNames[Result] + Tail then
      Exit;
  Result := -1;
end;

{ Splits a text into a number and what is around it }
function SplitNumber(const Text: string; out Before, After: string; out Number: Double):
  Boolean;
var
  First, Last, Code: Integer;
begin
  Result := False;
  Last := Length(Text);
  while (Last > 0) and not (Text[Last] in ['0'..'9']) do
    Dec(Last);
  if Last = 0 then
    Exit;
  First := Last;
  while (First > 1) and (Text[First - 1] in ['0'..'9']) do
    Dec(First);
  if Last - First > 14 then
    Exit;
  Before := Copy(Text, 1, First - 1);
  After := Copy(Text, Last + 1, MaxInt);
  { "1st" goes on, but "3 of a kind" does not }
  if (After <> '') and ((Before <> '') or (Pos(' ', After) > 0)) then
    Exit;
  Val(Copy(Text, First, Last - First + 1), Number, Code);
  Result := Code = 0;
end;

function FindSeries(const Cells: array of TSheetCell; IsDate: Boolean): TSeries;
var
  I, Day: Integer;
  Before, After: string;
  Number: Double;
begin
  Result := Default(TSeries);
  SetLength(Result.Values, Length(Cells));
  for I := 0 to High(Cells) do
  begin
    if Cells[I].Formula <> '' then
      Exit;
    case Cells[I].Value.Kind of
      vkNumber:
        Result.Values[I] := Cells[I].Value.Num;
      vkText:
        begin
          Day := DayIndex(Cells[I].Value.Text, After);
          if Day >= 0 then
          begin
            Before := '';
            Number := Day;
            Result.Cycle := 7;
          end
          else if not SplitNumber(Cells[I].Value.Text, Before, After, Number) then
            Exit;
          if (I > 0) and ((Before <> Result.Before) or (After <> Result.After)) then
            Exit;
          Result.Before := Before;
          Result.After := After;
          Result.Values[I] := Number;
        end;
    else
      Exit;
    end;
    if (I > 0) and (Cells[I].Value.Kind <> Cells[0].Value.Kind) then
      Exit;
  end;
  if (Cells[0].Value.Kind = vkText) and (Result.Before = '') and (Result.After = '월') then
    Result.Cycle := 12;
  { One number is copied, but one date and one text with a number go on }
  if Length(Cells) = 1 then
  begin
    Result.Step := 1;
    Result.Known := IsDate or (Cells[0].Value.Kind = vkText);
    Exit;
  end;
  Result.Step := (Result.Values[High(Cells)] - Result.Values[0]) / High(Cells);
  if Result.Cycle > 0 then
    Result.Step := Result.Values[1] - Result.Values[0];
  for I := 1 to High(Cells) do
    if (Result.Cycle = 0) and (Abs(Result.Values[I] - Result.Values[0] - I * Result.Step) >
      Abs(Result.Step) * 1E-9) then
      Exit;
  Result.Known := True;
end;

procedure TSheetDocument.Fill(Sheet: Integer; const Source, Target: TCellArea);
var
  Down, Backward: Boolean;
  Line, Lines, Count, I, At, Offset, First, Last: Integer;
  Cells: array of TSheetCell;
  Series: TSeries;
  Cell, Given: TSheetCell;
  Number: Double;
  Tail: string;

  function PlaceRow(Index: Integer): Integer;
  begin
    if Down then
      Result := Source.Row + Index
    else
      Result := Source.Row + Line;
  end;

  function PlaceColumn(Index: Integer): Integer;
  begin
    if Down then
      Result := Source.Column + Line
    else
      Result := Source.Column + Index;
  end;

begin
  if SameArea(Source, Target) then
    Exit;
  Down := (Target.LastRow > Source.LastRow) or (Target.Row < Source.Row);
  Backward := (Target.Row < Source.Row) or (Target.Column < Source.Column);
  CheckArrays(Sheet, Target);
  if Down then
  begin
    Count := Source.LastRow - Source.Row + 1;
    Lines := Source.LastColumn - Source.Column + 1;
    First := Count;
    Last := Target.LastRow - Source.Row;
    if Backward then
    begin
      First := Target.Row - Source.Row;
      Last := -1;
    end;
  end
  else
  begin
    Count := Source.LastColumn - Source.Column + 1;
    Lines := Source.LastRow - Source.Row + 1;
    First := Count;
    Last := Target.LastColumn - Source.Column;
    if Backward then
    begin
      First := Target.Column - Source.Column;
      Last := -1;
    end;
  end;
  BeginEdit('채우기', Sheet, Target, False);
  try
    SetLength(Cells, Count);
    for Line := 0 to Lines - 1 do
    begin
      for I := 0 to Count - 1 do
        Cells[I] := FBook[Sheet].CellAt(PlaceRow(I), PlaceColumn(I));
      Series := FindSeries(Cells, (Cells[0].Value.Kind = vkNumber) and
        IsDatePattern(FStyles.Look(Cells[0].Style).NumberFormat));
      for I := First to Last do
      begin
        At := ((I mod Count) + Count) mod Count;
        Given := Cells[At];
        Cell := EmptyCell(PlaceColumn(I), Given.Style);
        Cell.Marks := [cmContent];
        Cell.Value := Given.Value;
        if Given.Formula <> '' then
        begin
          Offset := I - At;
          Cell.Marks := Cell.Marks + [cmStale] + Given.Marks * [cmArray, cmUnknown];
          if Down then
            Cell.Formula := MoveFormula(Given.Formula, Offset, 0)
          else
            Cell.Formula := MoveFormula(Given.Formula, 0, Offset);
        end
        else if Series.Known then
        begin
          Number := Series.Values[0] + I * Series.Step;
          if Given.Value.Kind = vkNumber then
            Cell.Value := NumberValue(StrToFloatDef(LongText(Number), Number,
              DefaultFormatSettings))
          else if Series.Cycle = 7 then
          begin
            Number := Number - 7 * Floor(Number / 7);
            DayIndex(Given.Value.Text, Tail);
            Cell.Value := TextValue(DayNames[Trunc(Number)] + Tail);
          end
          else
          begin
            if Series.Cycle = 12 then
              Number := Number - 1 - 12 * Floor((Number - 1) / 12) + 1;
            Cell.Value := TextValue(Series.Before + LongText(Abs(Number)) + Series.After);
          end;
        end;
        WriteCell(Sheet, PlaceRow(I), Cell);
      end;
    end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

{ Sorting and finding }

procedure TSheetDocument.SortRows(Sheet: Integer; const Area: TCellArea; Column: Integer;
  Descending, HasHeading: Boolean);
var
  Part: TCellArea;
  Order, Work: array of Integer;
  Keys: array of TSheetValue;
  Cells: array of TSheetCell;
  Width, I, J, From: Integer;
  Cell: TSheetCell;

  function Compare(A, B: Integer): Integer;
  begin
    { Empty cells stand at the end in both directions }
    if (Keys[A].Kind = vkEmpty) or (Keys[B].Kind = vkEmpty) then
      Exit(Ord(Keys[A].Kind = vkEmpty) - Ord(Keys[B].Kind = vkEmpty));
    if (Keys[A].Kind = vkError) or (Keys[B].Kind = vkError) then
      Result := Ord(Keys[A].Kind = vkError) - Ord(Keys[B].Kind = vkError)
    else
      Result := CompareValues(Keys[A], Keys[B]);
    if Descending then
      Result := -Result;
  end;

  procedure Sort(Low, High: Integer);
  var
    Middle, A, B, K: Integer;
  begin
    if Low >= High then
      Exit;
    Middle := (Low + High) div 2;
    Sort(Low, Middle);
    Sort(Middle + 1, High);
    A := Low;
    B := Middle + 1;
    for K := Low to High do
      if (B > High) or ((A <= Middle) and (Compare(Order[A], Order[B]) <= 0)) then
      begin
        Work[K] := Order[A];
        Inc(A);
      end
      else
      begin
        Work[K] := Order[B];
        Inc(B);
      end;
    for K := Low to High do
      Order[K] := Work[K];
  end;

begin
  Part := Area;
  Part.LastRow := Min(Part.LastRow, FBook[Sheet].UsedArea.LastRow);
  Part.LastColumn := Min(Part.LastColumn, FBook[Sheet].UsedArea.LastColumn);
  if HasHeading then
    Inc(Part.Row);
  if Part.LastRow <= Part.Row then
    Exit;
  for I := 0 to High(FBook[Sheet].State.Merges) do
    if FBook[Sheet].State.Merges[I].Overlaps(Part) then
      raise ESheetEdit.Create('병합한 셀이 있는 범위는 정렬할 수 없습니다.');
  for I := 0 to High(FBook[Sheet].State.Arrays) do
    if not FBook[Sheet].State.Arrays[I].Area.IsCell and
      FBook[Sheet].State.Arrays[I].Area.Overlaps(Part) then
      raise ESheetEdit.Create('배열 수식이 있는 범위는 정렬할 수 없습니다.');
  Width := Part.LastColumn - Part.Column + 1;
  SetLength(Order, Part.LastRow - Part.Row + 1);
  SetLength(Work, Length(Order));
  SetLength(Keys, Length(Order));
  SetLength(Cells, Length(Order) * Width);
  for I := 0 to High(Order) do
  begin
    Order[I] := I;
    Keys[I] := FBook[Sheet].CellAt(Part.Row + I, Column).Value;
    for J := 0 to Width - 1 do
      Cells[I * Width + J] := FBook[Sheet].CellAt(Part.Row + I, Part.Column + J);
  end;
  Sort(0, High(Order));
  BeginEdit('정렬', Sheet, Area, False);
  try
    for I := 0 to High(Order) do
    begin
      From := Order[I];
      if From = I then
        Continue;
      for J := 0 to Width - 1 do
      begin
        Cell := Cells[From * Width + J];
        if IsBare(Cell) and (FBook[Sheet].Find(Part.Row + I, Part.Column + J) = nil) then
          Continue;
        if Cell.Formula <> '' then
          Cell.Formula := MoveFormula(Cell.Formula, I - From, 0);
        Cell.Marks := Cell.Marks * [cmArray, cmUnknown] + [cmContent];
        if Cell.Formula <> '' then
          Include(Cell.Marks, cmStale);
        WriteCell(Sheet, Part.Row + I, Cell);
      end;
    end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

function TSheetDocument.FindText(Sheet: Integer; const Text: string; Backward: Boolean;
  var Row, Column: Integer): Boolean;
var
  Wanted: string;
  Rows, Turn, R, At, Step: Integer;
  Cells: TSheetCells;

  function Matches(R, C: Integer): Boolean;
  begin
    Result := (Pos(Wanted, FoldText(ShownText(Sheet, R, C))) > 0) or
      (Pos(Wanted, FoldText(EditText(Sheet, R, C))) > 0);
  end;

begin
  Result := False;
  Wanted := FoldText(Text);
  Rows := FBook[Sheet].RowCount;
  if (Wanted = '') or (Rows = 0) then
    Exit;
  Step := 1;
  if Backward then
    Step := -1;
  { Once round the sheet, and the rest of the first row at the end }
  for Turn := 0 to Rows do
  begin
    R := ((Min(Row, Rows) + Turn * Step) mod Rows + Rows) mod Rows;
    Cells := FBook[Sheet].State.Rows[R].Cells;
    At := 0;
    if Backward then
      At := High(Cells);
    while (At >= 0) and (At <= High(Cells)) do
    begin
      if not ((Turn = 0) and (R = Row) and ((Cells[At].Column - Column) * Step <= 0)) and
        Matches(R, Cells[At].Column) then
      begin
        Row := R;
        Column := Cells[At].Column;
        Exit(True);
      end;
      Inc(At, Step);
    end;
  end;
end;

function TSheetDocument.ReplaceText(Sheet: Integer; const Areas: TCellAreas; const Text,
  Replacement: string): Integer;
var
  I, Row, At: Integer;
  Cell: TSheetCell;
  Old, New: string;
begin
  Result := 0;
  if (Text = '') or (Areas = nil) then
    Exit;
  BeginEdit('바꾸기', Sheet, Areas[0], False);
  try
    for I := 0 to High(Areas) do
      for Row := Areas[I].Row to Min(Areas[I].LastRow, FBook[Sheet].RowCount - 1) do
        for At := 0 to High(FBook[Sheet].State.Rows[Row].Cells) do
        begin
          Cell := FBook[Sheet].State.Rows[Row].Cells[At];
          if (Cell.Column < Areas[I].Column) or (Cell.Column > Areas[I].LastColumn) or
            (cmSpilled in Cell.Marks) then
            Continue;
          Old := EditText(Sheet, Row, Cell.Column);
          if Pos(FoldText(Text), FoldText(Old)) = 0 then
            Continue;
          New := StringReplace(Old, Text, Replacement, [rfReplaceAll, rfIgnoreCase]);
          if New = Old then
            Continue;
          try
            ReadEntry(New, Cell);
          except
            { The formula would be broken }
            on ESheetEdit do
              Continue;
          end;
          WriteCell(Sheet, Row, Cell);
          Inc(Result);
        end;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

{ Sheets }

function TSheetDocument.AddSheet: Integer;
var
  Number: Integer;
  Sheet: TSheet;
begin
  Number := SheetCount + 1;
  while FBook.SheetNumber('Sheet' + IntToStr(Number)) >= 0 do
    Inc(Number);
  BeginEdit('시트 넣기', FActive, CellArea(0, 0, 0, 0), True);
  try
    Result := FActive + 1;
    Sheet := TSheet.Create;
    Sheet.State.Name := 'Sheet' + IntToStr(Number);
    Sheet.State.Part := FPackage.AddSheet(Sheet.State.Name, Result);
    FBook.InsertSheet(Result, Sheet);
    FActive := Result;
    ReadNames;
    ReadTables;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.RenameSheet(Index: Integer; const Name: string);
var
  Problem, Old, Moved: string;
  I, Row, At: Integer;
  Change: TSheetChange;
  Cells: TSheetCells;
begin
  Old := FBook[Index].State.Name;
  if Name = Old then
    Exit;
  Problem := SheetNameProblem(Name);
  if Problem <> '' then
    raise ESheetEdit.Create(Problem);
  At := FBook.SheetNumber(Name);
  if (At >= 0) and (At <> Index) then
    raise ESheetEdit.Create('같은 이름의 시트가 이미 있습니다.');
  BeginEdit('시트 이름 바꾸기', Index, CellArea(0, 0, 0, 0), True);
  try
    FPackage.RenameSheet(Index, Name);
    Change := Default(TSheetChange);
    Change.Kind := scRename;
    Change.Name := Old;
    Change.NewName := Name;
    for I := 0 to SheetCount - 1 do
      with FBook[I] do
      begin
        if not State.IsWorksheet then
          Continue;
        NoteChange(I, Change);
        for Row := 0 to RowCount - 1 do
        begin
          Cells := nil;
          for At := 0 to High(State.Rows[Row].Cells) do
          begin
            if State.Rows[Row].Cells[At].Formula = '' then
              Continue;
            Moved := RenameSheetInFormula(State.Rows[Row].Cells[At].Formula, Old, Name);
            if Moved = State.Rows[Row].Cells[At].Formula then
              Continue;
            if Cells = nil then
            begin
              Cells := Copy(State.Rows[Row].Cells);
              State.Rows[Row].Cells := Cells;
            end;
            Cells[At].Formula := Moved;
          end;
        end;
      end;
    FBook[Index].State.Name := Name;
    FBook.Invalidate;
    ReadNames;
    ReadTables;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.DeleteSheet(Index: Integer);
var
  I, Row, At, Visible: Integer;
  Name: string;
  Names: TPartNames;
  Reader: TTagReader;

  procedure Refuse(const Where: string);
  begin
    raise ESheetEdit.Create(Where + '에서 이 시트를 쓰고 있어서 지울 수 없습니다.');
  end;

begin
  Name := FBook[Index].State.Name;
  Visible := 0;
  for I := 0 to SheetCount - 1 do
    if (I <> Index) and not FBook[I].State.Hidden then
      Inc(Visible);
  if Visible = 0 then
    raise ESheetEdit.Create('보이는 시트가 하나는 있어야 합니다.');
  for I := 0 to SheetCount - 1 do
    if I <> Index then
      for Row := 0 to FBook[I].RowCount - 1 do
        for At := 0 to High(FBook[I].State.Rows[Row].Cells) do
          if (FBook[I].State.Rows[Row].Cells[At].Formula <> '') and
            FormulaNamesSheet(FBook[I].State.Rows[Row].Cells[At].Formula, Name) then
            Refuse(FBook[I].State.Name + ' 시트의 ' + CellName(Row,
              FBook[I].State.Rows[Row].Cells[At].Column) + ' 셀');
  Reader.Init(FPackage.Read(FPackage.WorkbookPart));
  while Reader.Next do
    if (Reader.Name = 'definedName') and (Reader.Kind = tkOpen) and
      (Reader.Whole('localSheetId', -1) <> Index) and FormulaNamesSheet(Reader.Text, Name) then
      Refuse('이름 ' + Reader.Attribute('name'));
  Names := FPackage.PartsLike('xl/pivotCache/pivotCacheDefinition', '.xml');
  for I := 0 to High(Names) do
  begin
    Reader.Init(FPackage.Read(Names[I]));
    while Reader.Next do
      if (Reader.Name = 'worksheetSource') and SameSheetName(Reader.Attribute('sheet'),
        Name) then
        Refuse('피벗 테이블');
  end;
  BeginEdit('시트 삭제', Index, CellArea(0, 0, 0, 0), True);
  try
    FPackage.RemoveSheet(Index);
    { A chart on another sheet can still read this one }
    Names := FPackage.PartsLike('xl/charts/chart', '.xml');
    for I := 0 to High(Names) do
    begin
      Reader.Init(FPackage.Read(Names[I]));
      while Reader.Next do
        if (Reader.Name = 'f') and (Reader.Kind = tkOpen) and
          FormulaNamesSheet(Reader.Text, Name) then
          Refuse('차트');
    end;
    FBook.ExtractSheet(Index).Free;
    if FActive >= Index then
      FActive := Max(0, FActive - 1);
    while (FActive < SheetCount - 1) and FBook[FActive].State.Hidden do
      Inc(FActive);
    while (FActive > 0) and FBook[FActive].State.Hidden do
      Dec(FActive);
    ReadNames;
    ReadTables;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.MoveSheet(From, Target: Integer);
begin
  Target := EnsureRange(Target, 0, SheetCount - 1);
  if From = Target then
    Exit;
  BeginEdit('시트 옮기기', From, CellArea(0, 0, 0, 0), True);
  try
    FPackage.MoveSheet(From, Target);
    FBook.MoveSheet(From, Target);
    FActive := Target;
    ReadNames;
    ReadTables;
  except
    CancelEdit;
    raise;
  end;
  EndEdit;
end;

procedure TSheetDocument.HideSheet(Index: Integer; Hidden: Boolean);
var
  I, Visible: Integer;
begin
  if FBook[Index].State.Hidden = Hidden then
    Exit;
  Visible := 0;
  for I := 0 to SheetCount - 1 do
    if not FBook[I].State.Hidden then
      Inc(Visible);
  if Hidden and (Visible = 1) then
    raise ESheetEdit.Create('보이는 시트가 하나는 있어야 합니다.');
  BeginEdit('시트 숨기기', Index, CellArea(0, 0, 0, 0), True);
  FPackage.HideSheet(Index, Hidden);
  FBook[Index].State.Hidden := Hidden;
  FBook[Index].State.VeryHidden := False;
  if Hidden then
  begin
    while (FActive < SheetCount - 1) and FBook[FActive].State.Hidden do
      Inc(FActive);
    while (FActive > 0) and FBook[FActive].State.Hidden do
      Dec(FActive);
  end;
  EndEdit;
end;

end.
