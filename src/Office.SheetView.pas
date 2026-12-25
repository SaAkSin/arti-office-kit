{ Shows a workbook and lets it be edited with the mouse and the keyboard. The document is in
  Office.Sheet.Document, and what a sheet looks like in Office.Sheet.Picture. }
unit Office.SheetView;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.ExtCtrls, Vcl.Menus,
  Vcl.VectorGraphics, Office.Sheet.Types, Office.Sheet.Refs, Office.Sheet.Styles,
  Office.Sheet.Model, Office.Sheet.Document, Office.Sheet.Picture;

type
  { What the mouse does while its button is down }
  TSheetAction = (tsNone, tsCells, tsRows, tsColumns, tsFill, tsRowSize, tsColumnSize, tsPoint);

  TSheetMessage = procedure(Sender: TObject; const Text: string) of object;

  { What the bar below the sheet tells about the selected cells }
  TSheetSums = record
    Filled, Numbers: Integer;
    Sum: Double;
  end;

  TSheetView = class(TCustomControl)
  private
    FAction: TSheetAction;
    FAnchorRow, FAnchorColumn: Integer;
    FBlock: TCellBlock;
    FBlockText: string;
    FCopied: Boolean;
    FCopiedArea: TCellArea;
    { What an input method is still working on, before the editor opens }
    FComposition: string;
    FDocument: TSheetDocument;
    FDownX, FDownY, FMouseX, FMouseY: Integer;
    FEditing, FEndingEdit, FPasting, FSettingText: Boolean;
    { Typing began with a letter, so that the arrow keys leave the cell }
    FTyped: Boolean;
    FHorzBar, FVertBar: TScrollBar;
    FMemo: TMemo;
    FOldText: string;
    FPartner: TCustomEdit;
    FPicture: TSheetPicture;
    { The reference that the mouse has put into the formula: its place and length }
    FPointStart, FPointLength: Integer;
    { Where the sheets were left }
    FPlaces: array of record
      Sheet: TSheet;
      Row, Column, ScrollX, ScrollY: Integer;
    end;
    { The row or column whose edge is dragged, and where the edge is now }
    FSizing, FSizeEdge: Integer;
    FTimer: TTimer;
    FUpdatingBars: Boolean;
    FOnChange, FOnEditText, FOnSelect, FOnZoom: TNotifyEvent;
    FOnProblem: TSheetMessage;
    procedure Adopt(ADocument: TSheetDocument);
    procedure BarChanged(Sender: TObject);
    procedure DocumentChanged(Sender: TObject);
    procedure Drag;
    procedure DropDouble(X, Y: Integer);
    function EdgeAt(X, Y: Integer; out Axis: TSheetAxis): Integer;
    function GetActiveArea: TCellArea;
    function GetEditorText: string;
    function GetScale: Double;
    function GetSheet: TSheet;
    function GetSheetIndex: Integer;
    function IsEmptyAt(Row, Column: Integer): Boolean;
    procedure KeepPlace;
    procedure MemoChange(Sender: TObject);
    procedure MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure Move(DRow, DColumn: Integer; Extend: Boolean);
    { To the end of the cells that are filled, as Command with an arrow does }
    procedure Jump(DRow, DColumn: Integer; Extend: Boolean);
    { To the next cell, within the selection when it has several }
    procedure Step(DRow, DColumn: Integer);
    procedure PlaceMemo;
    procedure PutReference(const Area: TCellArea);
    procedure Report(E: Exception);
    procedure SelectionChanged;
    procedure SetEditorText(const Value: string);
    procedure SetScale(Value: Double);
    procedure SetSheetIndex(Value: Integer);
    procedure ShowFrames;
    procedure SizeLines(Axis: TSheetAxis; Index: Integer; Size: Double);
    procedure TimerTick(Sender: TObject);
    procedure UpdateBars;
    function ViewWidth: Integer;
    function ViewHeight: Integer;
    { Whether a click puts a reference into the formula that is being typed }
    function WantsReference: Boolean;
  protected
    procedure DblClick; override;
    procedure DoEnter; override;
    procedure DoExit; override;
    function DoMouseWheel(Shift: TShiftState; WheelDelta: Integer; MousePos: TPoint): Boolean; override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure Paint; override;
    procedure Resize; override;
    procedure TextComposition(const S: string); override;
    procedure TextInput(const S: string); override;
    function TextInputRect(out R: TRect): Boolean; override;
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;

    procedure NewBook;
    { A file that cannot be opened raises an exception and leaves the workbook as it is. }
    procedure LoadFromBytes(const Data: TBytes);
    procedure LoadFromFile(const FileName: string);
    { Writes to a file next to it first, so that the old one stays when this fails }
    procedure SaveToFile(const FileName: string);

    { Typing into the active cell }
    procedure BeginEdit(const Text: string; Typed: Boolean = False);
    procedure EditCell;
    { False when the text cannot be taken. Then it is still being typed. }
    function EndEdit(Keep: Boolean = True): Boolean;

    { The cell that is worked on, and what is selected }
    procedure SelectCell(ARow, AColumn: Integer; Extend: Boolean = False);
    procedure SelectArea(const Area: TCellArea);
    procedure SelectAll;
    procedure SelectLines(Axis: TSheetAxis);
    { To the cell that Return or Tab goes to }
    procedure Next(Aside, Back: Boolean);
    { "B5" or "A1:C3" }
    function GoToName(const Name: string): Boolean;
    function SelectionName: string;
    procedure MakeVisible(ARow, AColumn: Integer);
    function Sums: TSheetSums;
    function IsRow: Boolean;
    function IsColumn: Boolean;
    { The area around the active cell that is filled }
    function Region: TCellArea;

    procedure CopyToClipboard;
    procedure CutToClipboard;
    procedure PasteFromClipboard(Kind: TPasteKind = pkAll);
    function CanPaste: Boolean;
    procedure Clear(Contents: Boolean = True; Formats: Boolean = False);
    procedure SetStyle(const Change: TStyleChange);
    { The look of the active cell }
    function Look: TCellLook;
    procedure SetBorders(Kind: TBorderKind; const Line: TSheetLine);
    procedure ChangeDecimals(Change: Integer);
    procedure InsertLines(Axis: TSheetAxis);
    procedure DeleteLines(Axis: TSheetAxis);
    procedure HideLines(Axis: TSheetAxis; Hidden: Boolean);
    { Points for rows and letters for columns, below 0 for the usual size }
    procedure SetLineSize(Axis: TSheetAxis; Size: Double);
    procedure FitColumns;
    procedure ToggleMerge(Center: Boolean);
    function IsMerged: Boolean;
    { Keeps the rows above and the columns left of the active cell, or this many }
    procedure Freeze; overload;
    procedure Freeze(Rows, Columns: Integer); overload;
    { Goes on from the first row or column of the selection }
    procedure FillDown;
    procedure FillRight;
    { Sorts what is selected, or the filled cells around the active one, by the active column }
    procedure Sort(Descending: Boolean);
    { Puts a function below or right of numbers, with these numbers }
    procedure InsertFunction(const Name: string);
    { Begins to type a function, or puts it into the formula that is being typed }
    procedure TypeFunction(const Name: string);
    function Find(const Text: string; Backward: Boolean = False): Boolean;
    function ReplaceAll(const Text, Replacement: string): Integer;
    { In the active cell alone }
    function Replace(const Text, Replacement: string): Boolean;
    procedure Undo;
    procedure Redo;

    procedure AddSheet;
    procedure RenameSheet(const Name: string);
    procedure DeleteSheet;
    procedure MoveSheet(Step: Integer);
    { Shows the next sheet that is not hidden, or with -1 the one before }
    procedure StepSheet(Step: Integer);
    procedure HideSheet;
    procedure ShowSheet(Index: Integer);

    procedure Zoom(Factor: Double; X, Y: Integer);
    { Draws what the control shows }
    procedure Draw(ACanvas: TVectorCanvas);

    property Action: TSheetAction read FAction;
    property ActiveArea: TCellArea read GetActiveArea;
    property Document: TSheetDocument read FDocument;
    property Editing: Boolean read FEditing;
    { What is in the editor, or in the active cell. Setting it begins to edit. }
    property EditorText: string read GetEditorText write SetEditorText;
    property Memo: TMemo read FMemo;
    { Another field that shows the text of the cell. References go there while it has the
      keyboard. }
    property Partner: TCustomEdit read FPartner write FPartner;
    property Picture: TSheetPicture read FPicture;
    { 1 is the real size }
    property Scale: Double read GetScale write SetScale;
    property Sheet: TSheet read GetSheet;
    property SheetIndex: Integer read GetSheetIndex write SetSheetIndex;
  published
    property Align;
    property Anchors;
    property Enabled;
    property Font;
    property PopupMenu;
    property TabOrder;
    property TabStop default True;
    property Visible;
    { The workbook has changed }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    { The text that is being typed has changed, or typing has begun or ended }
    property OnEditText: TNotifyEvent read FOnEditText write FOnEditText;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    { An edit that cannot be done, with a sentence for people. Without a handler it raises an
      exception. }
    property OnProblem: TSheetMessage read FOnProblem write FOnProblem;
    { Something else is selected, or another sheet is shown }
    property OnSelect: TNotifyEvent read FOnSelect write FOnSelect;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

implementation

uses
  Math, DateUtils, System.UITypes, Vcl.Backend, Vcl.Clipbrd, Office.Ui, Office.Sheet.Package,
  Office.FieldUndo;

const
  SmallestScale = 0.25;
  LargestScale = 4;
  { How near the mouse has to be to an edge }
  EdgeReach = 4;
  { The colors of the areas that a formula reads }
  ReferenceColors: array[0..5] of TColor = (TColor($CA6B2F), TColor($3B3BC9), TColor($A0409A),
    TColor($4B8B2B), TColor($2A7DD9), TColor($8C8A22));

type
  TFoundReference = record
    { Bytes of the text }
    Start, Count: Integer;
    Area: TCellArea;
  end;
  TFoundReferences = array of TFoundReference;

{ The areas of the same sheet that a formula names }
function FindReferences(const Text, SheetName: string): TFoundReferences;
var
  At, Start: Integer;
  Area: TCellArea;
  Name: string;

  function IsPart(C: Char): Boolean;
  begin
    Result := C in ['A'..'Z', 'a'..'z', '0'..'9', '$', '_', '.', ':', '\', #$80..#$FF];
  end;

begin
  Result := nil;
  if Copy(Text, 1, 1) <> '=' then
    Exit;
  At := 2;
  Name := '';
  while At <= Length(Text) do
  begin
    Start := At;
    if Text[At] in ['"', ''''] then
    begin
      { A quote within is written twice, which looks like the next text }
      Inc(At);
      while (At <= Length(Text)) and (Text[At] <> Text[Start]) do
        Inc(At);
      Inc(At);
      if (Text[Start] = '''') and (At <= Length(Text)) and (Text[At] = '!') then
      begin
        Name := UnquoteSheet(Copy(Text, Start, At - Start));
        Inc(At);
        Continue;
      end;
    end
    else if IsPart(Text[At]) then
    begin
      while (At <= Length(Text)) and IsPart(Text[At]) do
        Inc(At);
      if (At <= Length(Text)) and (Text[At] = '!') then
      begin
        Name := Copy(Text, Start, At - Start);
        Inc(At);
        Continue;
      end;
      if not ((At <= Length(Text)) and (Text[At] = '(')) and
        ((Name = '') or SameSheetName(Name, SheetName)) and
        ParseArea(Copy(Text, Start, At - Start), Area) then
      begin
        SetLength(Result, Length(Result) + 1);
        Result[High(Result)].Start := Start;
        Result[High(Result)].Count := At - Start;
        Result[High(Result)].Area := Area;
      end;
    end
    else
      Inc(At);
    Name := '';
  end;
end;

{ The bytes before a place that counts the letters of UTF-16, as fields do }
function BytesBefore(const Text: string; Place: Integer): Integer;
begin
  Result := Length(UTF8Encode(Copy(UTF8Decode(Text), 1, Place)));
end;

constructor TSheetView.Create(AOwner: TComponent);

  function NewBar(Kind: TScrollBarKind): TScrollBar;
  begin
    Result := TScrollBar.Create(Self);
    Result.Kind := Kind;
    Result.TabStop := False;
    Result.SmallChange := 20;
    Result.OnChange := BarChanged;
    InsertInternal(Result);
  end;

begin
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  FMemo := TMemo.Create(Self);
  FMemo.Visible := False;
  FMemo.ParentFont := False;
  FMemo.BorderStyle := bsNone;
  FMemo.TabStop := False;
  FMemo.WantReturns := True;
  FMemo.WantTabs := True;
  FMemo.OnChange := MemoChange;
  FMemo.OnKeyDown := MemoKeyDown;
  InsertInternal(FMemo);
  FHorzBar := NewBar(sbHorizontal);
  FVertBar := NewBar(sbVertical);
  FTimer := TTimer.Create(Self);
  FTimer.Enabled := False;
  FTimer.Interval := 60;
  FTimer.OnTimer := TimerTick;
  SetBounds(0, 0, 640, 400);
  NewBook;
end;

destructor TSheetView.Destroy;
begin
  { The fields tell of changes while they go. }
  if FMemo <> nil then
    FMemo.OnChange := nil;
  inherited Destroy;
  FPicture.Free;
  FDocument.Free;
end;

{ Files }

procedure TSheetView.Adopt(ADocument: TSheetDocument);
var
  OldPicture: TSheetPicture;
  OldDocument: TSheetDocument;
  Factor: Double;
begin
  EndEdit(False);
  Factor := 1;
  if FPicture <> nil then
    Factor := FPicture.Scale;
  { A sheet that is hidden is not shown first }
  while (ADocument.Active < ADocument.SheetCount - 1) and ADocument[ADocument.Active].State.Hidden do
    ADocument.Active := ADocument.Active + 1;
  while (ADocument.Active > 0) and ADocument[ADocument.Active].State.Hidden do
    ADocument.Active := ADocument.Active - 1;
  OldPicture := FPicture;
  OldDocument := FDocument;
  FPicture := TSheetPicture.Create(ADocument, Font);
  FPicture.Scale := Factor;
  FDocument := ADocument;
  FDocument.OnChange := DocumentChanged;
  OldPicture.Free;
  OldDocument.Free;
  FPlaces := nil;
  FCopied := False;
  FBlock := Default(TCellBlock);
  FBlockText := '';
  FAnchorRow := 0;
  FAnchorColumn := 0;
  FAction := tsNone;
  UpdateBars;
  SelectionChanged;
end;

procedure TSheetView.NewBook;
begin
  Adopt(TSheetDocument.Create);
end;

procedure TSheetView.LoadFromBytes(const Data: TBytes);
begin
  Adopt(TSheetDocument.CreateFrom(Data));
end;

procedure TSheetView.LoadFromFile(const FileName: string);
var
  Stream: TBytesStream;
begin
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    LoadFromBytes(Copy(Stream.Bytes, 0, Stream.Size));
  finally
    Stream.Free;
  end;
end;

procedure TSheetView.SaveToFile(const FileName: string);
var
  Data: TBytes;
  Stream: TFileStream;
  Partial: string;
begin
  if not EndEdit then
    raise ESheetEdit.Create('입력 중인 수식을 먼저 고쳐야 저장할 수 있습니다.');
  Data := FDocument.Save(LocalTimeToUniversal(Now));
  Partial := FileName + '.part';
  try
    Stream := TFileStream.Create(Partial, fmCreate);
    try
      Stream.WriteBuffer(Data[0], Length(Data));
    finally
      Stream.Free;
    end;
    if not RenameFile(Partial, FileName) then
      raise EFCreateError.CreateFmt('Cannot write %s', [FileName]);
  except
    SysUtils.DeleteFile(Partial);
    raise;
  end;
  FDocument.MarkSaved;
end;

{ The state }

procedure TSheetView.Report(E: Exception);
begin
  { Only what is written for people }
  if not Assigned(FOnProblem) or not ((E is ESheetEdit) or (E is ESheetPackage) or
    (E is ESheetStyles) or (E is ESheetRead)) then
    raise E at ExceptAddr
  else
    FOnProblem(Self, E.Message);
end;

procedure TSheetView.DocumentChanged(Sender: TObject);
begin
  if not FPasting then
  begin
    { What was cut may not be at its place any more, so it is only copied then. }
    FCopied := False;
    FBlock.Cut := False;
  end;
  if FDocument.Active <> SheetIndex then
    SetSheetIndex(FDocument.Active)
  else
    FPicture.Measure;
  ShowFrames;
  UpdateBars;
  PlaceMemo;
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TSheetView.SelectionChanged;
begin
  Invalidate;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

function TSheetView.GetSheet: TSheet;
begin
  Result := FPicture.Sheet;
end;

function TSheetView.GetSheetIndex: Integer;
begin
  Result := FPicture.SheetIndex;
end;

procedure TSheetView.KeepPlace;
var
  I: Integer;
begin
  I := 0;
  while (I < Length(FPlaces)) and (FPlaces[I].Sheet <> Sheet) do
    Inc(I);
  if I = Length(FPlaces) then
    SetLength(FPlaces, I + 1);
  FPlaces[I].Sheet := Sheet;
  FPlaces[I].Row := FPicture.Row;
  FPlaces[I].Column := FPicture.Column;
  FPlaces[I].ScrollX := FPicture.ScrollX;
  FPlaces[I].ScrollY := FPicture.ScrollY;
end;

procedure TSheetView.SetSheetIndex(Value: Integer);
var
  I: Integer;
  Area: TCellArea;
begin
  if (Value < 0) or (Value >= FDocument.SheetCount) then
    Exit;
  if (Value = SheetIndex) and (FDocument[Value] = Sheet) then
    Exit;
  if not EndEdit then
    Exit;
  KeepPlace;
  FDocument.Active := Value;
  FPicture.ScrollX := 0;
  FPicture.ScrollY := 0;
  Area := CellArea(0, 0, 0, 0);
  for I := 0 to High(FPlaces) do
    if FPlaces[I].Sheet = FDocument[Value] then
    begin
      FPicture.ScrollX := FPlaces[I].ScrollX;
      FPicture.ScrollY := FPlaces[I].ScrollY;
      Area := CellArea(FPlaces[I].Row, FPlaces[I].Column, FPlaces[I].Row, FPlaces[I].Column);
    end;
  FPicture.SheetIndex := Value;
  FPicture.Row := Area.Row;
  FPicture.Column := Area.Column;
  SetLength(FPicture.Areas, 1);
  FPicture.Areas[0] := FPicture.WholeCell(Area.Row, Area.Column);
  FAnchorRow := Area.Row;
  FAnchorColumn := Area.Column;
  ShowFrames;
  UpdateBars;
  SelectionChanged;
end;

function TSheetView.GetActiveArea: TCellArea;
begin
  Result := FPicture.Areas[High(FPicture.Areas)];
end;

function TSheetView.IsRow: Boolean;
begin
  Result := (ActiveArea.Column = 0) and (ActiveArea.LastColumn = MaxSheetColumns - 1);
end;

function TSheetView.IsColumn: Boolean;
begin
  Result := (ActiveArea.Row = 0) and (ActiveArea.LastRow = MaxSheetRows - 1);
end;

function TSheetView.IsEmptyAt(Row, Column: Integer): Boolean;
var
  Cell: PSheetCell;
begin
  Cell := Sheet.Find(Row, Column);
  Result := (Cell = nil) or (Cell.Value.Kind = vkEmpty) and (Cell.Formula = '');
end;

function TSheetView.Look: TCellLook;
begin
  Result := FDocument.CellLook(SheetIndex, FPicture.Row, FPicture.Column);
end;

function TSheetView.Sums: TSheetSums;
var
  I, J, K: Integer;
begin
  Result := Default(TSheetSums);
  { Cells of overlapping areas count once }
  for I := 0 to High(Sheet.State.Rows) do
    with Sheet.State.Rows[I] do
      for J := 0 to High(Cells) do
      begin
        if Cells[J].Value.Kind = vkEmpty then
          Continue;
        for K := 0 to High(FPicture.Areas) do
          if FPicture.Areas[K].Contains(I, Cells[J].Column) then
          begin
            Inc(Result.Filled);
            if Cells[J].Value.Kind = vkNumber then
            begin
              Inc(Result.Numbers);
              Result.Sum := Result.Sum + Cells[J].Value.Num;
            end;
            Break;
          end;
      end;
end;

{ Selecting }

procedure TSheetView.SelectCell(ARow, AColumn: Integer; Extend: Boolean);
var
  Cell: TCellArea;
begin
  ARow := EnsureRange(ARow, 0, MaxSheetRows - 1);
  AColumn := EnsureRange(AColumn, 0, MaxSheetColumns - 1);
  if not EndEdit then
    Exit;
  if Extend then
    FPicture.Areas[High(FPicture.Areas)] := Sheet.WholeMerges(AreaBetween(FAnchorRow,
      FAnchorColumn, ARow, AColumn))
  else
  begin
    Cell := FPicture.WholeCell(ARow, AColumn);
    FPicture.Row := Cell.Row;
    FPicture.Column := Cell.Column;
    FAnchorRow := Cell.Row;
    FAnchorColumn := Cell.Column;
    SetLength(FPicture.Areas, 1);
    FPicture.Areas[0] := Cell;
  end;
  MakeVisible(ARow, AColumn);
  SelectionChanged;
end;

procedure TSheetView.SelectArea(const Area: TCellArea);
begin
  SelectCell(Area.Row, Area.Column);
  if Editing then
    Exit;
  FPicture.Areas[0] := Sheet.WholeMerges(Area);
  SelectionChanged;
end;

procedure TSheetView.SelectAll;
begin
  if not EndEdit then
    Exit;
  SetLength(FPicture.Areas, 1);
  FPicture.Areas[0] := CellArea(0, 0, MaxSheetRows - 1, MaxSheetColumns - 1);
  SelectionChanged;
end;

procedure TSheetView.SelectLines(Axis: TSheetAxis);
var
  Area: TCellArea;
begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  if Axis = saRow then
    Area := CellArea(Area.Row, 0, Area.LastRow, MaxSheetColumns - 1)
  else
    Area := CellArea(0, Area.Column, MaxSheetRows - 1, Area.LastColumn);
  FPicture.Areas[High(FPicture.Areas)] := Area;
  SelectionChanged;
end;

function TSheetView.GoToName(const Name: string): Boolean;
var
  Area: TCellArea;
begin
  Result := ParseArea(Trim(Name), Area);
  if Result then
    SelectArea(Area);
end;

function TSheetView.SelectionName: string;
begin
  Result := CellName(FPicture.Row, FPicture.Column);
  if FAction in [tsCells, tsRows, tsColumns] then
    if not SameArea(ActiveArea, FPicture.WholeCell(FPicture.Row, FPicture.Column)) then
      Result := AreaName(ActiveArea);
end;

procedure TSheetView.MakeVisible(ARow, AColumn: Integer);
var
  Top, Bottom, Start, Room: Integer;
begin
  with FPicture do
  begin
    if ARow >= Sheet.State.FrozenRows then
    begin
      Start := RowTop(Sheet.State.FrozenRows);
      Room := Trunc((ViewHeight - FrozenBottom) / Scale);
      Top := RowTop(ARow) - Start;
      Bottom := RowTop(ARow + 1) - Start;
      if Bottom > ScrollY + Room then
        ScrollY := Bottom - Room;
      if Top < ScrollY then
        ScrollY := Top;
    end;
    if AColumn >= Sheet.State.FrozenColumns then
    begin
      Start := ColumnLeft(Sheet.State.FrozenColumns);
      Room := Trunc((ViewWidth - FrozenRight) / Scale);
      Top := ColumnLeft(AColumn) - Start;
      Bottom := ColumnLeft(AColumn + 1) - Start;
      if Bottom > ScrollX + Room then
        ScrollX := Bottom - Room;
      if Top < ScrollX then
        ScrollX := Top;
    end;
  end;
  UpdateBars;
end;

{ The next line that is not hidden, and the same one at the end }
function NextLine(Sheet: TSheet; Axis: TSheetAxis; Index, Step: Integer): Integer;
var
  Last: Integer;
begin
  Last := MaxSheetRows - 1;
  if Axis = saColumn then
    Last := MaxSheetColumns - 1;
  Result := Index + Step;
  while (Result >= 0) and (Result <= Last) and ((Axis = saRow) and Sheet.RowIsHidden(Result) or
    (Axis = saColumn) and Sheet.ColumnIsHidden(Result)) do
    Result := Result + Step;
  if (Result < 0) or (Result > Last) then
    Result := Index;
end;

procedure TSheetView.Move(DRow, DColumn: Integer; Extend: Boolean);
var
  Row, Column, I: Integer;
  Area: TCellArea;
begin
  Area := FPicture.WholeCell(FPicture.Row, FPicture.Column);
  if Extend then
  begin
    { The side opposite to where the selection began moves }
    Area := ActiveArea;
    Row := Area.Row;
    if FAnchorRow <= Area.Row then
      Row := Area.LastRow;
    Column := Area.Column;
    if FAnchorColumn <= Area.Column then
      Column := Area.LastColumn;
    if IsRow then
      Column := MaxSheetColumns - 1;
    if IsColumn then
      Row := MaxSheetRows - 1;
  end
  else
  begin
    Row := FPicture.Row;
    Column := FPicture.Column;
    if DRow > 0 then
      Row := Area.LastRow;
    if DColumn > 0 then
      Column := Area.LastColumn;
  end;
  for I := 1 to Abs(DRow) do
    Row := NextLine(Sheet, saRow, Row, Sign(DRow));
  for I := 1 to Abs(DColumn) do
    Column := NextLine(Sheet, saColumn, Column, Sign(DColumn));
  if Extend and (IsRow or IsColumn) then
  begin
    Area := ActiveArea;
    if IsRow then
      FPicture.Areas[High(FPicture.Areas)] := CellArea(Min(Row, FAnchorRow), 0,
        Max(Row, FAnchorRow), MaxSheetColumns - 1)
    else
      FPicture.Areas[High(FPicture.Areas)] := CellArea(0, Min(Column, FAnchorColumn),
        MaxSheetRows - 1, Max(Column, FAnchorColumn));
    SelectionChanged;
    Exit;
  end;
  SelectCell(Row, Column, Extend);
end;

procedure TSheetView.Jump(DRow, DColumn: Integer; Extend: Boolean);
var
  Row, Column, LastRow, LastColumn: Integer;
  Used: TCellArea;

  function Inside: Boolean;
  begin
    Result := (Row + DRow >= 0) and (Column + DColumn >= 0) and (Row + DRow <= LastRow) and
      (Column + DColumn <= LastColumn);
  end;

begin
  Used := Sheet.UsedArea;
  LastRow := MaxSheetRows - 1;
  LastColumn := MaxSheetColumns - 1;
  Row := FPicture.Row;
  Column := FPicture.Column;
  if Extend then
  begin
    if DRow <> 0 then
      if FAnchorRow <= ActiveArea.Row then
        Row := ActiveArea.LastRow
      else
        Row := ActiveArea.Row;
    if DColumn <> 0 then
      if FAnchorColumn <= ActiveArea.Column then
        Column := ActiveArea.LastColumn
      else
        Column := ActiveArea.Column;
  end;
  if not Inside then
    Exit;
  if IsEmptyAt(Row, Column) or IsEmptyAt(Row + DRow, Column + DColumn) then
  begin
    { To the next cell with something in it, or to the end }
    repeat
      Inc(Row, DRow);
      Inc(Column, DColumn);
      if (DRow > 0) and (Row > Used.LastRow) then
        Row := LastRow;
      if (DColumn > 0) and (Column > Used.LastColumn) then
        Column := LastColumn;
    until not Inside or not IsEmptyAt(Row, Column);
  end
  else
    while Inside and not IsEmptyAt(Row + DRow, Column + DColumn) do
    begin
      Inc(Row, DRow);
      Inc(Column, DColumn);
    end;
  if Extend then
  begin
    { The other side stays as it is }
    if DRow <> 0 then
      if FAnchorColumn <= ActiveArea.Column then
        Column := ActiveArea.LastColumn
      else
        Column := ActiveArea.Column;
    if DColumn <> 0 then
      if FAnchorRow <= ActiveArea.Row then
        Row := ActiveArea.LastRow
      else
        Row := ActiveArea.Row;
  end;
  SelectCell(Row, Column, Extend);
end;

procedure TSheetView.Step(DRow, DColumn: Integer);
var
  Area, Cell: TCellArea;
  Row, Column, I, Count: Integer;
begin
  Area := ActiveArea;
  Cell := FPicture.WholeCell(FPicture.Row, FPicture.Column);
  if (Length(FPicture.Areas) > 1) or SameArea(Area, Cell) then
  begin
    Move(DRow, DColumn, False);
    Exit;
  end;
  { Around within the selection, row by row or column by column }
  Row := FPicture.Row;
  Column := FPicture.Column;
  Count := Min(1000000, (Area.LastRow - Area.Row + 1) * Int64(Area.LastColumn - Area.Column + 1));
  for I := 1 to Count do
  begin
    Inc(Row, DRow);
    Inc(Column, DColumn);
    if Row > Area.LastRow then
    begin
      Row := Area.Row;
      Inc(Column);
    end
    else if Row < Area.Row then
    begin
      Row := Area.LastRow;
      Dec(Column);
    end
    else if Column > Area.LastColumn then
    begin
      Column := Area.Column;
      Inc(Row);
    end
    else if Column < Area.Column then
    begin
      Column := Area.LastColumn;
      Dec(Row);
    end;
    if Column > Area.LastColumn then
      Column := Area.Column;
    if Column < Area.Column then
      Column := Area.LastColumn;
    if Row > Area.LastRow then
      Row := Area.Row;
    if Row < Area.Row then
      Row := Area.LastRow;
    Cell := FPicture.WholeCell(Row, Column);
    if (Cell.Row = Row) and (Cell.Column = Column) and not Sheet.RowIsHidden(Row) and
      not Sheet.ColumnIsHidden(Column) then
      Break;
  end;
  FPicture.Row := Row;
  FPicture.Column := Column;
  MakeVisible(Row, Column);
  SelectionChanged;
end;

procedure TSheetView.Next(Aside, Back: Boolean);
begin
  if Aside then
    Step(0, 1 - 2 * Ord(Back))
  else
    Step(1 - 2 * Ord(Back), 0);
end;

function TSheetView.Region: TCellArea;
var
  Used: TCellArea;
  Grown: Boolean;

  function Filled(Row, Column, LastRow, LastColumn: Integer): Boolean;
  var
    I, J: Integer;
  begin
    for I := Max(0, Row) to Min(LastRow, Used.LastRow) do
      for J := Max(0, Column) to Min(LastColumn, Used.LastColumn) do
        if not IsEmptyAt(I, J) then
          Exit(True);
    Result := False;
  end;

begin
  Used := Sheet.UsedArea;
  Result := FPicture.WholeCell(FPicture.Row, FPicture.Column);
  repeat
    Grown := False;
    if (Result.Row > 0) and Filled(Result.Row - 1, Result.Column - 1, Result.Row - 1,
      Result.LastColumn + 1) then
    begin
      Dec(Result.Row);
      Grown := True;
    end;
    if (Result.LastRow < Used.LastRow) and Filled(Result.LastRow + 1, Result.Column - 1,
      Result.LastRow + 1, Result.LastColumn + 1) then
    begin
      Inc(Result.LastRow);
      Grown := True;
    end;
    if (Result.Column > 0) and Filled(Result.Row - 1, Result.Column - 1, Result.LastRow + 1,
      Result.Column - 1) then
    begin
      Dec(Result.Column);
      Grown := True;
    end;
    if (Result.LastColumn < Used.LastColumn) and Filled(Result.Row - 1, Result.LastColumn + 1,
      Result.LastRow + 1, Result.LastColumn + 1) then
    begin
      Inc(Result.LastColumn);
      Grown := True;
    end;
  until not Grown;
  { A side that is empty does not belong to it, when the active cell lies beside the others. }
  while (Result.LastRow > Result.Row) and not Filled(Result.Row, Result.Column, Result.Row,
    Result.LastColumn) do
    Inc(Result.Row);
  while (Result.LastRow > Result.Row) and not Filled(Result.LastRow, Result.Column,
    Result.LastRow, Result.LastColumn) do
    Dec(Result.LastRow);
end;

{ Typing }

function TSheetView.GetEditorText: string;
begin
  if FEditing then
    Result := FMemo.Text
  else
    Result := FDocument.EditText(SheetIndex, FPicture.Row, FPicture.Column);
end;

procedure TSheetView.SetEditorText(const Value: string);
begin
  if not FEditing then
    BeginEdit(EditorText);
  if not FEditing or (FMemo.Text = Value) then
    Exit;
  FSettingText := True;
  try
    SetFieldText(FMemo, Value);
  finally
    FSettingText := False;
  end;
  ShowFrames;
  PlaceMemo;
end;

procedure TSheetView.BeginEdit(const Text: string; Typed: Boolean);
begin
  if FEditing or not Sheet.State.IsWorksheet then
    Exit;
  MakeVisible(FPicture.Row, FPicture.Column);
  FOldText := EditorText;
  FEditing := True;
  FTyped := Typed;
  FCopied := False;
  FPointLength := 0;
  FPicture.Editing := True;
  FSettingText := True;
  try
    SetFieldText(FMemo, Text);
  finally
    FSettingText := False;
  end;
  ShowFrames;
  PlaceMemo;
  FMemo.Visible := True;
  if HandleAllocated and FMemo.CanFocus and ((FPartner = nil) or not FPartner.Focused) then
    FMemo.SetFocus;
  FMemo.SelStart := Length(UTF8Decode(Text));
  FMemo.SelLength := 0;
  Invalidate;
  if Assigned(FOnEditText) then
    FOnEditText(Self);
end;

procedure TSheetView.EditCell;
begin
  BeginEdit(EditorText);
end;

function TSheetView.EndEdit(Keep: Boolean): Boolean;
var
  Text: string;
  Had: Boolean;
begin
  Result := True;
  if not FEditing or FEndingEdit then
    Exit;
  FEndingEdit := True;
  try
    Text := StringReplace(FMemo.Text, #13#10, #10, [rfReplaceAll]);
    if Keep and (Text <> FOldText) then
    try
      { The cell is shown again when the document tells of the change }
      FEditing := False;
      FPicture.Editing := False;
      FDocument.SetText(SheetIndex, FPicture.Row, FPicture.Column, Text);
    except
      on E: Exception do
      begin
        FEditing := True;
        FPicture.Editing := True;
        Report(E);
        Exit(False);
      end;
    end;
    FEditing := False;
    FPicture.Editing := False;
    Had := HandleAllocated and (FMemo.Focused or (FPartner <> nil) and FPartner.Focused);
    if Had and CanFocus then
      SetFocus;
    FMemo.Visible := False;
    ShowFrames;
    Invalidate;
  finally
    FEndingEdit := False;
  end;
  if Assigned(FOnEditText) then
    FOnEditText(Self);
end;

procedure TSheetView.MemoChange(Sender: TObject);
begin
  if FSettingText or not FEditing then
    Exit;
  FPointLength := 0;
  ShowFrames;
  PlaceMemo;
  if Assigned(FOnEditText) then
    FOnEditText(Self);
end;

procedure TSheetView.MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
var
  Pressed: Word;
  Text: string;
begin
  Pressed := Key;
  Key := 0;
  case Pressed of
    vkReturn:
      if ssAlt in Shift then
        FMemo.SelText := #10
      else if Shift * [ssCtrl, ssMeta] <> [] then
      begin
        { The same text for everything that is selected }
        Text := StringReplace(FMemo.Text, #13#10, #10, [rfReplaceAll]);
        if EndEdit and (Length(FPicture.Areas) = 1) and not ActiveArea.IsCell then
        try
          FDocument.SetTexts(SheetIndex, ActiveArea, Text);
        except
          on E: Exception do
            Report(E);
        end;
      end
      else if EndEdit then
        Step(1 - 2 * Ord(ssShift in Shift), 0);
    vkTab:
      if EndEdit then
        Step(0, 1 - 2 * Ord(ssShift in Shift));
    vkEscape:
      EndEdit(False);
    vkUp, vkDown, vkLeft, vkRight:
      { After the first letter an arrow leaves the cell. Within a formula it moves the caret. }
      if FTyped and (Shift = []) and (Copy(FMemo.Text, 1, 1) <> '=') then
      begin
        if EndEdit then
          case Pressed of
            vkUp: Move(-1, 0, False);
            vkDown: Move(1, 0, False);
            vkLeft: Move(0, -1, False);
            vkRight: Move(0, 1, False);
          end;
      end
      else
        Key := Pressed;
  else
    Key := Pressed;
  end;
end;

{ Over the cell, and as large as the text needs }
procedure TSheetView.PlaceMemo;
var
  Box: TRect;
  Cell: TCellLook;
  Lines: TTextArray;
  Line: string;
  Wide, High, Size: Double;
  I: Integer;
begin
  if not FEditing then
    Exit;
  Box := FPicture.CellRect(FPicture.Row, FPicture.Column);
  if (Box.Bottom <= FPicture.FrozenBottom) and (FPicture.Row >= Sheet.State.FrozenRows) or
    (Box.Right <= FPicture.FrozenRight) and (FPicture.Column >= Sheet.State.FrozenColumns) then
  begin
    { Out of view, but it keeps the keyboard }
    FMemo.SetBounds(-300, -100, 200, 24);
    Exit;
  end;
  Cell := Look;
  Size := EnsureRange(Cell.FontSize * 4 / 3 * Scale, 9, 200);
  FMemo.Font.Name := Cell.FontName;
  FMemo.Font.Height := -Round(Size);
  FMemo.Font.Style := FPicture.CellSpec(Cell).Style;
  if FMemo.WordWrap <> Cell.Wrap then
    FMemo.WordWrap := Cell.Wrap;
  Wide := Box.Right - Box.Left - 3;
  High := Box.Bottom - Box.Top - 3;
  if Cell.Wrap then
    Lines := FPicture.TextLines(FMemo.Text, Cell, Wide / Scale - 12)
  else
    Lines := FPicture.TextLines(FMemo.Text, Cell, 1E9);
  if not Cell.Wrap then
    for Line in Lines do
      Wide := Max(Wide, Backend.MeasureTextAt(Line, FPicture.CellSpec(Cell), Size) + Size + 12);
  High := Max(High, Length(Lines) * Size * 1.35 + 2);
  Wide := Max(40, Min(Wide, ViewWidth - Box.Left - 4));
  High := Max(16, Min(High, ViewHeight - Box.Top - 4));
  I := Round(High);
  FMemo.SetBounds(Box.Left + 1, Box.Top + 1, Round(Wide), I);
  Invalidate;
end;

procedure TSheetView.ShowFrames;
var
  Found: TFoundReferences;
  I: Integer;
begin
  FPicture.Frames := nil;
  if FEditing then
  begin
    Found := FindReferences(FMemo.Text, Sheet.State.Name);
    SetLength(FPicture.Frames, Length(Found));
    for I := 0 to High(Found) do
    begin
      FPicture.Frames[I].Area := Found[I].Area;
      FPicture.Frames[I].Color := ReferenceColors[I mod Length(ReferenceColors)];
      FPicture.Frames[I].Dashed := False;
    end;
  end
  else if FCopied and (FBlock.Sheet = SheetIndex) then
  begin
    SetLength(FPicture.Frames, 1);
    FPicture.Frames[0].Area := FCopiedArea;
    FPicture.Frames[0].Color := UiAccentDark;
    FPicture.Frames[0].Dashed := True;
  end;
  Invalidate;
end;

function TSheetView.WantsReference: Boolean;
var
  Editor: TCustomEdit;
  Text: string;
  At: Integer;
begin
  Result := False;
  if not FEditing or (Copy(FMemo.Text, 1, 1) <> '=') then
    Exit;
  if FPointLength > 0 then
    Exit(True);
  Editor := FMemo;
  if (FPartner <> nil) and FPartner.Focused then
    Editor := FPartner;
  Text := Editor.Text;
  At := BytesBefore(Text, Editor.SelStart);
  while (At > 1) and (Text[At] = ' ') do
    Dec(At);
  Result := (At >= 1) and (Text[At] in ['=', '(', ',', ';', '+', '-', '*', '/', '^', '&', '<', '>',
    ':', '{']);
end;

procedure TSheetView.PutReference(const Area: TCellArea);
var
  Editor: TCustomEdit;
  Name: string;
  Start: Integer;
begin
  Editor := FMemo;
  if (FPartner <> nil) and FPartner.Focused then
    Editor := FPartner;
  Name := AreaName(Area);
  Start := Editor.SelStart;
  if FPointLength > 0 then
  begin
    { In place of the one that the mouse has put there }
    Start := FPointStart;
    Editor.SelStart := Start;
    Editor.SelLength := FPointLength;
  end;
  Editor.SelText := Name;
  FPointStart := Start;
  FPointLength := Length(Name);
  Editor.SelStart := Start + Length(Name);
  Editor.SelLength := 0;
end;

{ Scrolling }

function TSheetView.ViewWidth: Integer;
begin
  Result := Max(1, ClientWidth - Backend.ScrollBarSize);
end;

function TSheetView.ViewHeight: Integer;
begin
  Result := Max(1, ClientHeight - Backend.ScrollBarSize);
end;

procedure TSheetView.UpdateBars;
var
  Used: TCellArea;
  Bar: Integer;

  procedure SetBar(Control: TScrollBar; Start, Finish, Limit, Page: Integer;
    var Position: Integer);
  var
    Most: Integer;
  begin
    Page := Max(10, Page);
    Position := EnsureRange(Position, 0, Max(0, Limit - Start - Page));
    { There is always more below, up to the end of the sheet. }
    Most := Min(Max(Finish - Start, Position + Page) + Page div 2, Max(Page, Limit - Start));
    Control.PageSize := Page;
    Control.SetParams(Position, 0, Most - 1);
    Control.LargeChange := Page;
  end;

begin
  if FUpdatingBars or (FVertBar = nil) or (FPicture = nil) or
    (csDestroying in ComponentState) then
    Exit;
  FUpdatingBars := True;
  try
    Bar := Backend.ScrollBarSize;
    FPicture.Width := ViewWidth;
    FPicture.Height := ViewHeight;
    FPicture.Arrange;
    Used := Sheet.UsedArea;
    with FPicture do
    begin
      SetBar(FVertBar, RowTop(Sheet.State.FrozenRows), RowTop(Used.LastRow + 1),
        RowTop(MaxSheetRows), Trunc((Height - FrozenBottom) / Scale), ScrollY);
      SetBar(FHorzBar, ColumnLeft(Sheet.State.FrozenColumns), ColumnLeft(Used.LastColumn + 1),
        ColumnLeft(MaxSheetColumns), Trunc((Width - FrozenRight) / Scale), ScrollX);
    end;
    FVertBar.SetBounds(ViewWidth, 0, Bar, ViewHeight);
    FHorzBar.SetBounds(0, ViewHeight, ViewWidth, Bar);
  finally
    FUpdatingBars := False;
  end;
end;

procedure TSheetView.BarChanged(Sender: TObject);
begin
  if FUpdatingBars or (FPicture = nil) then
    Exit;
  FPicture.ScrollY := FVertBar.Position;
  FPicture.ScrollX := FHorzBar.Position;
  FPicture.Arrange;
  PlaceMemo;
  Invalidate;
end;

function TSheetView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  if Shift * [ssCtrl, ssMeta] <> [] then
    Zoom(Exp(WheelDelta / 1200), MousePos.X, MousePos.Y)
  else
  begin
    if ssShift in Shift then
      Dec(FPicture.ScrollX, Round(WheelDelta / 2 / Scale))
    else
      Dec(FPicture.ScrollY, Round(WheelDelta / 2 / Scale));
    UpdateBars;
    PlaceMemo;
    Invalidate;
  end;
  Result := True;
end;

function TSheetView.GetScale: Double;
begin
  Result := FPicture.Scale;
end;

procedure TSheetView.SetScale(Value: Double);
begin
  Zoom(Value / Scale, FPicture.FrozenRight, FPicture.FrozenBottom);
end;

procedure TSheetView.Zoom(Factor: Double; X, Y: Integer);
var
  Value, PlaceX, PlaceY: Double;
begin
  Value := EnsureRange(Scale * Factor, SmallestScale, LargestScale);
  { The usual size is easy to hit }
  if Abs(Value - 1) < 0.02 then
    Value := 1;
  with FPicture do
  begin
    PlaceX := Max(0, X - FrozenRight) / Scale + ScrollX;
    PlaceY := Max(0, Y - FrozenBottom) / Scale + ScrollY;
    Scale := Value;
    ScrollX := Round(PlaceX - Max(0, X - FrozenRight) / Scale);
    ScrollY := Round(PlaceY - Max(0, Y - FrozenBottom) / Scale);
  end;
  UpdateBars;
  PlaceMemo;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TSheetView.Resize;
begin
  inherited Resize;
  UpdateBars;
  PlaceMemo;
end;

{ The mouse }

{ The row or column whose edge is at this place of the headers, or -1 }
function TSheetView.EdgeAt(X, Y: Integer; out Axis: TSheetAxis): Integer;
var
  Index, Edge: Integer;
begin
  Result := -1;
  Axis := saColumn;
  if (Y < SheetHeaderHeight) and (X >= FPicture.HeaderWidth) then
  begin
    Index := FPicture.ColumnAt(X);
    Edge := FPicture.EdgeX(Index + 1);
    if Abs(Edge - X) <= EdgeReach then
      Exit(Index);
    Edge := FPicture.EdgeX(Index);
    if (Index > 0) and (Abs(Edge - X) <= EdgeReach) then
      Exit(Index - 1);
  end
  else if (X < FPicture.HeaderWidth) and (Y >= SheetHeaderHeight) then
  begin
    Axis := saRow;
    Index := FPicture.RowAt(Y);
    Edge := FPicture.EdgeY(Index + 1);
    if Abs(Edge - Y) <= EdgeReach then
      Exit(Index);
    Edge := FPicture.EdgeY(Index);
    if (Index > 0) and (Abs(Edge - Y) <= EdgeReach) then
      Exit(Index - 1);
  end;
end;

procedure TSheetView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Row, Column: Integer;
  Axis: TSheetAxis;
  Handle: TRect;
  Adds: Boolean;

  procedure Take(const Area: TCellArea; AnchorRow, AnchorColumn: Integer);
  begin
    if ssShift in Shift then
    begin
      Drag;
      Exit;
    end;
    FAnchorRow := AnchorRow;
    FAnchorColumn := AnchorColumn;
    if Adds then
      SetLength(FPicture.Areas, Length(FPicture.Areas) + 1)
    else
      SetLength(FPicture.Areas, 1);
    FPicture.Areas[High(FPicture.Areas)] := Area;
    FPicture.Row := AnchorRow;
    FPicture.Column := AnchorColumn;
    SelectionChanged;
  end;

begin
  FMouseX := X;
  FMouseY := Y;
  if (ssDouble in Shift) and (Button = mbLeft) then
  begin
    { DblClick came before this, and what it began goes on. }
    inherited MouseDown(Button, Shift, X, Y);
    Exit;
  end;
  FAction := tsNone;
  FDownX := X;
  FDownY := Y;
  Row := FPicture.RowAt(Max(Y, SheetHeaderHeight));
  Column := FPicture.ColumnAt(Max(X, FPicture.HeaderWidth));
  if (Button = mbLeft) and WantsReference and (X >= FPicture.HeaderWidth) and
    (Y >= SheetHeaderHeight) and
    not FPicture.WholeCell(FPicture.Row, FPicture.Column).Contains(Row, Column) then
  begin
    FAnchorRow := Row;
    FAnchorColumn := Column;
    PutReference(FPicture.WholeCell(Row, Column));
    FAction := tsPoint;
    Exit;
  end;
  if not EndEdit then
    Exit;
  if CanFocus and not Focused then
    SetFocus;
  if Button = mbLeft then
  begin
    Handle := FPicture.HandleRect;
    InflateRect(Handle, 2, 2);
    if PtInRect(Handle, Point(X, Y)) then
    begin
      FAction := tsFill;
      FPicture.Filling := True;
      FPicture.FillArea := ActiveArea;
      inherited MouseDown(Button, Shift, X, Y);
      Exit;
    end;
    FSizing := EdgeAt(X, Y, Axis);
    if FSizing >= 0 then
    begin
      FAction := tsColumnSize;
      FSizeEdge := X;
      if Axis = saRow then
      begin
        FAction := tsRowSize;
        FSizeEdge := Y;
      end;
      Invalidate;
      inherited MouseDown(Button, Shift, X, Y);
      Exit;
    end;
  end;
  Adds := Shift * [ssCtrl, ssMeta] <> [];
  if (X < FPicture.HeaderWidth) and (Y < SheetHeaderHeight) then
    SelectAll
  else if Y < SheetHeaderHeight then
  begin
    if (Button <> mbLeft) and IsColumn and FPicture.IsSelected(0, Column) then
    begin
      inherited MouseDown(Button, Shift, X, Y);
      Exit;
    end;
    FAction := tsColumns;
    Take(CellArea(0, Column, MaxSheetRows - 1, Column), Max(FPicture.RowAt(FPicture.FrozenBottom),
      0) * Ord(Sheet.State.FrozenRows = 0), Column);
  end
  else if X < FPicture.HeaderWidth then
  begin
    if (Button <> mbLeft) and IsRow and FPicture.IsSelected(Row, 0) then
    begin
      inherited MouseDown(Button, Shift, X, Y);
      Exit;
    end;
    FAction := tsRows;
    Take(CellArea(Row, 0, Row, MaxSheetColumns - 1), Row, Max(FPicture.ColumnAt(
      FPicture.FrozenRight), 0) * Ord(Sheet.State.FrozenColumns = 0));
  end
  else if (Button = mbLeft) or not FPicture.IsSelected(Row, Column) then
  begin
    FAction := tsCells;
    with FPicture.WholeCell(Row, Column) do
      Take(FPicture.WholeCell(Row, Column), Row, Column);
  end;
  if Button <> mbLeft then
    FAction := tsNone;
  FTimer.Enabled := FAction in [tsCells, tsRows, tsColumns];
  inherited MouseDown(Button, Shift, X, Y);
end;

{ The selection goes on to where the mouse is }
procedure TSheetView.Drag;
var
  Row, Column, Down, Aside: Integer;
  Area, Source: TCellArea;
begin
  Row := FPicture.RowAt(EnsureRange(FMouseY, SheetHeaderHeight, Max(SheetHeaderHeight,
    ViewHeight - 1)));
  Column := FPicture.ColumnAt(EnsureRange(FMouseX, FPicture.HeaderWidth,
    Max(FPicture.HeaderWidth, ViewWidth - 1)));
  case FAction of
    tsCells:
      Area := Sheet.WholeMerges(AreaBetween(FAnchorRow, FAnchorColumn, Row, Column));
    tsRows:
      Area := CellArea(Min(Row, FAnchorRow), 0, Max(Row, FAnchorRow), MaxSheetColumns - 1);
    tsColumns:
      Area := CellArea(0, Min(Column, FAnchorColumn), MaxSheetRows - 1,
        Max(Column, FAnchorColumn));
    tsPoint:
      begin
        PutReference(Sheet.WholeMerges(AreaBetween(FAnchorRow, FAnchorColumn, Row, Column)));
        Exit;
      end;
    tsFill:
      begin
        { Only into one direction: the one that the mouse went further }
        Source := ActiveArea;
        Area := Source;
        Down := Max(FMouseY - FPicture.EdgeY(Source.LastRow + 1), FPicture.EdgeY(Source.Row) -
          FMouseY);
        Aside := Max(FMouseX - FPicture.EdgeX(Source.LastColumn + 1), FPicture.EdgeX(
          Source.Column) - FMouseX);
        if Down >= Aside then
        begin
          Area.Row := Min(Area.Row, Row);
          Area.LastRow := Max(Area.LastRow, Row);
        end
        else
        begin
          Area.Column := Min(Area.Column, Column);
          Area.LastColumn := Max(Area.LastColumn, Column);
        end;
        FPicture.FillArea := Area;
        Invalidate;
        Exit;
      end;
  else
    Exit;
  end;
  if SameArea(Area, ActiveArea) then
    Exit;
  FPicture.Areas[High(FPicture.Areas)] := Area;
  SelectionChanged;
end;

procedure TSheetView.TimerTick(Sender: TObject);
var
  X, Y: Integer;
begin
  if FAction = tsNone then
  begin
    FTimer.Enabled := False;
    Exit;
  end;
  X := FPicture.ScrollX;
  Y := FPicture.ScrollY;
  if FAction in [tsCells, tsRows, tsFill, tsPoint] then
    if FMouseY >= ViewHeight then
      Inc(FPicture.ScrollY, 20 + (FMouseY - ViewHeight))
    else if (FMouseY < FPicture.FrozenBottom) and (FMouseY < FDownY) and (FPicture.ScrollY > 0) then
      Dec(FPicture.ScrollY, 20);
  if FAction in [tsCells, tsColumns, tsFill, tsPoint] then
    if FMouseX >= ViewWidth then
      Inc(FPicture.ScrollX, 20 + (FMouseX - ViewWidth))
    else if (FMouseX < FPicture.FrozenRight) and (FMouseX < FDownX) and (FPicture.ScrollX > 0) then
      Dec(FPicture.ScrollX, 20);
  if (X = FPicture.ScrollX) and (Y = FPicture.ScrollY) then
    Exit;
  UpdateBars;
  Drag;
  Invalidate;
end;

procedure TSheetView.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  Axis: TSheetAxis;
  Handle: TRect;
begin
  inherited MouseMove(Shift, X, Y);
  FMouseX := X;
  FMouseY := Y;
  case FAction of
    tsNone:
      begin
        Handle := FPicture.HandleRect;
        if EdgeAt(X, Y, Axis) >= 0 then
        begin
          Cursor := crSizeWE;
          if Axis = saRow then
            Cursor := crSizeNS;
        end
        else if PtInRect(Handle, Point(X, Y)) then
          Cursor := crCross
        else
          Cursor := crDefault;
      end;
    tsRowSize:
      begin
        FSizeEdge := Max(Y, SheetHeaderHeight);
        Invalidate;
      end;
    tsColumnSize:
      begin
        FSizeEdge := Max(X, FPicture.HeaderWidth);
        Invalidate;
      end;
  else
    Drag;
  end;
end;

procedure TSheetView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Done: TSheetAction;
  Source, Target: TCellArea;
  Size: Double;
begin
  Done := FAction;
  FAction := tsNone;
  FTimer.Enabled := False;
  case Done of
    tsFill:
      begin
        FPicture.Filling := False;
        Source := ActiveArea;
        Target := FPicture.FillArea;
        if not SameArea(Source, Target) then
        try
          FDocument.Fill(SheetIndex, Source, Target);
          FPicture.Areas[High(FPicture.Areas)] := Target;
        except
          on E: Exception do
            Report(E);
        end;
        SelectionChanged;
      end;
    tsColumnSize:
      if X <> FDownX then
      begin
        Size := FPicture.ColumnLeft(FSizing + 1) - FPicture.ColumnLeft(FSizing) +
          (X - FDownX) / Scale;
        SizeLines(saColumn, FSizing, PixelsToLetters(Max(0, Round(Size))));
      end;
    tsRowSize:
      if Y <> FDownY then
      begin
        Size := FPicture.RowTop(FSizing + 1) - FPicture.RowTop(FSizing) + (Y - FDownY) / Scale;
        SizeLines(saRow, FSizing, Min(409.5, Max(0, Round(Size)) * 3 / 4));
      end;
    tsCells, tsRows, tsColumns:
      { The name box shows the active cell again }
      SelectionChanged;
  end;
  Invalidate;
  inherited MouseUp(Button, Shift, X, Y);
end;

{ With other rows or columns that are selected whole }
procedure TSheetView.SizeLines(Axis: TSheetAxis; Index: Integer; Size: Double);
var
  I, First, Last: Integer;
  All: Boolean;
begin
  All := False;
  for I := 0 to High(FPicture.Areas) do
    with FPicture.Areas[I] do
      if Axis = saRow then
        All := All or (Column = 0) and (LastColumn = MaxSheetColumns - 1) and (Index >= Row) and
          (Index <= LastRow)
      else
        All := All or (Row = 0) and (LastRow = MaxSheetRows - 1) and (Index >= Column) and
          (Index <= LastColumn);
  try
    if not All then
    begin
      if Size = 0 then
        FDocument.SetHidden(SheetIndex, Axis, Index, Index, True)
      else
        FDocument.SetSize(SheetIndex, Axis, Index, Index, Size);
      Exit;
    end;
    for I := 0 to High(FPicture.Areas) do
    begin
      First := FPicture.Areas[I].Column;
      Last := FPicture.Areas[I].LastColumn;
      if Axis = saRow then
      begin
        First := FPicture.Areas[I].Row;
        Last := FPicture.Areas[I].LastRow;
      end;
      if Size = 0 then
        FDocument.SetHidden(SheetIndex, Axis, First, Last, True)
      else
        FDocument.SetSize(SheetIndex, Axis, First, Last, Size);
    end;
  except
    on E: Exception do
      Report(E);
  end;
end;

{ A double click on the small square fills down as far as the cells beside go }
procedure TSheetView.DropDouble(X, Y: Integer);
var
  Area, Target: TCellArea;
  Column: Integer;
begin
  Area := ActiveArea;
  Target := Area;
  Column := Area.Column - 1;
  if (Column < 0) or IsEmptyAt(Area.LastRow + 1, Column) then
    Column := Area.LastColumn + 1;
  while (Target.LastRow < MaxSheetRows - 1) and not IsEmptyAt(Target.LastRow + 1, Column) do
    Inc(Target.LastRow);
  if SameArea(Area, Target) then
    Exit;
  try
    FDocument.Fill(SheetIndex, Area, Target);
    FPicture.Areas[High(FPicture.Areas)] := Target;
  except
    on E: Exception do
      Report(E);
  end;
  SelectionChanged;
end;

procedure TSheetView.DblClick;
var
  Axis: TSheetAxis;
  Index: Integer;
  Handle: TRect;
begin
  inherited DblClick;
  FAction := tsNone;
  FPicture.Filling := False;
  Index := EdgeAt(FDownX, FDownY, Axis);
  Handle := FPicture.HandleRect;
  InflateRect(Handle, 2, 2);
  if Index >= 0 then
  begin
    if Axis = saRow then
      SizeLines(saRow, Index, -1)
    else
      SizeLines(saColumn, Index, FPicture.FittingWidth(Index));
  end
  else if PtInRect(Handle, Point(FDownX, FDownY)) then
    DropDouble(FDownX, FDownY)
  else if (FDownX >= FPicture.HeaderWidth) and (FDownY >= SheetHeaderHeight) and not Editing then
    EditCell;
end;

{ The keyboard }

function TSheetView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Shift * [ssCtrl, ssMeta, ssAlt] = []) and ((Key = vkReturn) or (Key = vkTab) or
    (Key = vkEscape) and FCopied);
end;

procedure TSheetView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Pressed: Word;
  Extend: Boolean;
  Page: Integer;
  Used: TCellArea;
begin
  inherited KeyDown(Key, Shift);
  Pressed := Key;
  Extend := ssShift in Shift;
  if ssAlt in Shift then
    Exit;
  if Shift * [ssCtrl, ssMeta] <> [] then
  begin
    Key := 0;
    { The others are in the menus. These are also for the field of a cell, so they cannot be. }
    case Pressed of
      Ord('C'): CopyToClipboard;
      Ord('X'): CutToClipboard;
      Ord('V'): PasteFromClipboard;
      Ord('A'): SelectAll;
      vkUp: Jump(-1, 0, Extend);
      vkDown: Jump(1, 0, Extend);
      vkLeft: Jump(0, -1, Extend);
      vkRight: Jump(0, 1, Extend);
      vkPrior: StepSheet(-1);
      vkNext: StepSheet(1);
      vkHome: SelectCell(0, 0, Extend);
      vkEnd:
        begin
          Used := Sheet.UsedArea;
          SelectCell(Used.LastRow, Used.LastColumn, Extend);
        end;
      vkSpace: SelectLines(saColumn);
    else
      Key := Pressed;
    end;
    Exit;
  end;
  Key := 0;
  Page := Max(1, Trunc((ViewHeight - FPicture.FrozenBottom) / Scale / Max(1,
    FPicture.RowTop(FPicture.Row + 1) - FPicture.RowTop(FPicture.Row))) - 1);
  case Pressed of
    vkUp: Move(-1, 0, Extend);
    vkDown: Move(1, 0, Extend);
    vkLeft: Move(0, -1, Extend);
    vkRight: Move(0, 1, Extend);
    vkReturn: Step(1 - 2 * Ord(Extend), 0);
    vkTab: Step(0, 1 - 2 * Ord(Extend));
    vkHome: SelectCell(FPicture.Row, 0, Extend);
    vkPrior, vkNext:
      begin
        Inc(FPicture.ScrollY, (1 - 2 * Ord(Pressed = vkPrior)) * Page * (FPicture.RowTop(
          FPicture.Row + 1) - FPicture.RowTop(FPicture.Row)));
        FPicture.ScrollY := Max(0, FPicture.ScrollY);
        Move((1 - 2 * Ord(Pressed = vkPrior)) * Page, 0, Extend);
      end;
    vkF2: EditCell;
    vkDelete: Clear;
    vkBack: BeginEdit('', True);
    vkSpace:
      if Extend then
        SelectLines(saRow)
      else
        Key := Pressed;
    vkEscape:
      if FCopied then
      begin
        FCopied := False;
        FBlock.Cut := False;
        ShowFrames;
      end
      else
        Key := Pressed;
  else
    Key := Pressed;
  end;
end;

{ Typing into a cell begins to edit it with that text. }
function TSheetView.TextInputRect(out R: TRect): Boolean;
begin
  Result := not FEditing and Sheet.State.IsWorksheet;
  if not Result then
    Exit;
  R := FPicture.CellRect(FPicture.Row, FPicture.Column);
  R := Bounds(R.Left + 3, R.Top + 2, 1, Max(10, R.Bottom - R.Top - 4));
end;

procedure TSheetView.TextComposition(const S: string);
begin
  FComposition := S;
  if S <> '' then
    MakeVisible(FPicture.Row, FPicture.Column);
  Invalidate;
end;

procedure TSheetView.TextInput(const S: string);
begin
  FComposition := '';
  if S = '' then
    Exit;
  if FEditing then
    FMemo.SelText := S
  else
    BeginEdit(S, True);
end;

procedure TSheetView.DoEnter;
begin
  inherited DoEnter;
  Invalidate;
end;

procedure TSheetView.DoExit;
begin
  inherited DoExit;
  FComposition := '';
  Invalidate;
end;

{ Commands }

procedure TSheetView.CopyToClipboard;
var
  Limited, Used: TCellArea;
begin
  if not EndEdit then
    Exit;
  FCopiedArea := ActiveArea;
  { Whole rows and columns end with the last cell }
  Limited := FCopiedArea;
  Used := Sheet.UsedArea;
  if Limited.LastRow = MaxSheetRows - 1 then
    Limited.LastRow := Max(Limited.Row, Used.LastRow);
  if Limited.LastColumn = MaxSheetColumns - 1 then
    Limited.LastColumn := Max(Limited.Column, Used.LastColumn);
  FBlock := FDocument.CopyBlock(SheetIndex, Limited);
  Clipboard.AsText := FDocument.AreaText(SheetIndex, Limited);
  { The clipboard may write the ends of the lines in another way. }
  FBlockText := Clipboard.AsText;
  FCopied := True;
  ShowFrames;
end;

procedure TSheetView.CutToClipboard;
begin
  CopyToClipboard;
  if not Editing then
    FBlock.Cut := True;
end;

function TSheetView.CanPaste: Boolean;
begin
  Result := Clipboard.AsText <> '';
end;

procedure TSheetView.PasteFromClipboard(Kind: TPasteKind);
var
  Text: string;
  Filled: TCellArea;
begin
  if not EndEdit then
    Exit;
  Text := Clipboard.AsText;
  FPasting := True;
  try
    if (FBlock.Rows > 0) and (Text = FBlockText) then
    begin
      Filled := FDocument.PasteBlock(SheetIndex, ActiveArea, FBlock, Kind);
      if FBlock.Cut then
      begin
        { What was moved is not there any more }
        FBlock := Default(TCellBlock);
        FCopied := False;
        ShowFrames;
      end;
    end
    else if (Text <> '') and (Kind <> pkFormats) then
      Filled := FDocument.PasteText(SheetIndex, ActiveArea.Row, ActiveArea.Column, Text)
    else
      Exit;
    SelectArea(Filled);
  except
    on E: Exception do
    begin
      FPasting := False;
      Report(E);
    end;
  end;
  FPasting := False;
end;

procedure TSheetView.Clear(Contents, Formats: Boolean);
begin
  if not EndEdit then
    Exit;
  try
    if Contents then
      FDocument.ClearContents(SheetIndex, FPicture.Areas);
    if Formats then
      FDocument.ClearFormats(SheetIndex, FPicture.Areas);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.SetStyle(const Change: TStyleChange);
begin
  if not EndEdit then
    Exit;
  try
    FDocument.SetStyle(SheetIndex, FPicture.Areas, Change);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.SetBorders(Kind: TBorderKind; const Line: TSheetLine);
begin
  if not EndEdit then
    Exit;
  try
    FDocument.SetBorders(SheetIndex, FPicture.Areas, Kind, Line);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.ChangeDecimals(Change: Integer);
begin
  if not EndEdit then
    Exit;
  try
    FDocument.ChangeDecimals(SheetIndex, FPicture.Areas, Change);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.InsertLines(Axis: TSheetAxis);
var
  Area: TCellArea;
begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  try
    if Axis = saRow then
      FDocument.InsertLines(SheetIndex, saRow, Area.Row, Area.LastRow - Area.Row + 1)
    else
      FDocument.InsertLines(SheetIndex, saColumn, Area.Column,
        Area.LastColumn - Area.Column + 1);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.DeleteLines(Axis: TSheetAxis);
var
  Area: TCellArea;
begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  try
    if Axis = saRow then
      FDocument.DeleteLines(SheetIndex, saRow, Area.Row, Area.LastRow - Area.Row + 1)
    else
      FDocument.DeleteLines(SheetIndex, saColumn, Area.Column,
        Area.LastColumn - Area.Column + 1);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.HideLines(Axis: TSheetAxis; Hidden: Boolean);
var
  Area: TCellArea;
begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  try
    if Axis = saRow then
      FDocument.SetHidden(SheetIndex, saRow, Area.Row, Area.LastRow, Hidden)
    else
      FDocument.SetHidden(SheetIndex, saColumn, Area.Column, Area.LastColumn, Hidden);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.SetLineSize(Axis: TSheetAxis; Size: Double);
var
  Area: TCellArea;
begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  try
    if Axis = saRow then
      FDocument.SetSize(SheetIndex, saRow, Area.Row, Area.LastRow, Size)
    else
      FDocument.SetSize(SheetIndex, saColumn, Area.Column, Area.LastColumn, Size);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.FitColumns;
var
  Area: TCellArea;
  I: Integer;
  Wide: Double;
begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  try
    for I := Area.Column to Min(Area.LastColumn, Max(Area.Column, Sheet.UsedArea.LastColumn)) do
    begin
      Wide := FPicture.FittingWidth(I);
      if Wide > 0 then
        FDocument.SetSize(SheetIndex, saColumn, I, I, Wide);
    end;
  except
    on E: Exception do
      Report(E);
  end;
end;

function TSheetView.IsMerged: Boolean;
var
  Area: TCellArea;
begin
  Result := Sheet.MergeAt(FPicture.Row, FPicture.Column, Area);
end;

procedure TSheetView.ToggleMerge(Center: Boolean);
begin
  if not EndEdit then
    Exit;
  try
    if IsMerged then
      FDocument.UnmergeCells(SheetIndex, ActiveArea)
    else if not ActiveArea.IsCell then
      FDocument.MergeCells(SheetIndex, ActiveArea, Center);
  except
    on E: Exception do
      Report(E);
  end;
  SelectionChanged;
end;

procedure TSheetView.Freeze(Rows, Columns: Integer);
begin
  if not EndEdit then
    Exit;
  try
    FPicture.ScrollX := 0;
    FPicture.ScrollY := 0;
    FDocument.Freeze(SheetIndex, Rows, Columns);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.Freeze;
begin
  if (Sheet.State.FrozenRows > 0) or (Sheet.State.FrozenColumns > 0) then
    Freeze(0, 0)
  else
    Freeze(FPicture.Row, FPicture.Column);
end;

procedure TSheetView.FillDown;
var
  Area, Source: TCellArea;
begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  { One row takes over the row above it }
  if (Area.Row = Area.LastRow) and (Area.Row > 0) then
    Dec(Area.Row);
  Source := Area;
  Source.LastRow := Source.Row;
  try
    if not SameArea(Area, Source) then
      FDocument.PasteBlock(SheetIndex, CellArea(Area.Row + 1, Area.Column, Area.LastRow,
        Area.LastColumn), FDocument.CopyBlock(SheetIndex, Source), pkAll);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.FillRight;
var
  Area, Source: TCellArea;
begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  if (Area.Column = Area.LastColumn) and (Area.Column > 0) then
    Dec(Area.Column);
  Source := Area;
  Source.LastColumn := Source.Column;
  try
    if not SameArea(Area, Source) then
      FDocument.PasteBlock(SheetIndex, CellArea(Area.Row, Area.Column + 1, Area.LastRow,
        Area.LastColumn), FDocument.CopyBlock(SheetIndex, Source), pkAll);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.Sort(Descending: Boolean);
var
  Area: TCellArea;
  I: Integer;
  Heading, Texts: Boolean;
begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  if Area.IsCell then
    Area := Region
  else
  begin
    Area.LastRow := Min(Area.LastRow, Max(Area.Row, Sheet.UsedArea.LastRow));
    Area.LastColumn := Min(Area.LastColumn, Max(Area.Column, Sheet.UsedArea.LastColumn));
  end;
  { The first row is a heading when it has only texts, and something else follows below or
    its letters are bold. }
  Heading := False;
  Texts := Area.LastRow > Area.Row;
  for I := Area.Column to Area.LastColumn do
    if not (Sheet.CellAt(Area.Row, I).Value.Kind in [vkText, vkEmpty]) then
      Texts := False;
  if Texts then
    for I := Area.Column to Area.LastColumn do
      if Sheet.CellAt(Area.Row, I).Value.Kind = vkText then
        Heading := Heading or (Sheet.CellAt(Area.Row + 1, I).Value.Kind in [vkNumber,
          vkLogical]) or FDocument.CellLook(SheetIndex, Area.Row, I).Bold and
          not FDocument.CellLook(SheetIndex, Area.Row + 1, I).Bold;
  try
    FDocument.SortRows(SheetIndex, Area, EnsureRange(FPicture.Column, Area.Column,
      Area.LastColumn), Descending, Heading);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.InsertFunction(const Name: string);
var
  Area: TCellArea;
  Row, Column, First: Integer;
  Text: string;

  function IsNumber(ARow, AColumn: Integer): Boolean;
  begin
    Result := (ARow >= 0) and (AColumn >= 0) and
      (Sheet.CellAt(ARow, AColumn).Value.Kind = vkNumber);
  end;

begin
  if not EndEdit then
    Exit;
  Area := ActiveArea;
  if SameArea(Area, FPicture.WholeCell(FPicture.Row, FPicture.Column)) or IsRow or IsColumn then
  begin
    { The numbers above, or else those on the left, can still be changed before Return }
    Row := FPicture.Row;
    Column := FPicture.Column;
    Text := '';
    First := Row;
    while IsNumber(First - 1, Column) do
      Dec(First);
    if First < Row then
      Text := AreaName(CellArea(First, Column, Row - 1, Column))
    else
    begin
      First := Column;
      while IsNumber(Row, First - 1) do
        Dec(First);
      if First < Column then
        Text := AreaName(CellArea(Row, First, Row, Column - 1));
    end;
    BeginEdit('=' + Name + '(' + Text + ')', False);
    if FEditing then
      FMemo.SelStart := FMemo.SelStart - 1;
    Exit;
  end;
  { Below each column of the selection. An empty last row takes the results. }
  Row := Area.LastRow + 1;
  First := 0;
  for Column := Area.Column to Area.LastColumn do
    if not IsEmptyAt(Area.LastRow, Column) then
      First := 1;
  if (First = 0) and (Area.LastRow > Area.Row) then
  begin
    Dec(Row);
    Dec(Area.LastRow);
  end;
  try
    for Column := Area.Column to Area.LastColumn do
      if not Sheet.ColumnIsHidden(Column) then
        FDocument.SetText(SheetIndex, Row, Column, '=' + Name + '(' + AreaName(CellArea(Area.Row,
          Column, Area.LastRow, Column)) + ')');
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.TypeFunction(const Name: string);
begin
  if not FEditing then
    BeginEdit('=' + Name + '(')
  else if (FPartner <> nil) and FPartner.Focused then
    FPartner.SelText := Name + '('
  else
    FMemo.SelText := Name + '(';
end;

function TSheetView.Find(const Text: string; Backward: Boolean): Boolean;
var
  Row, Column: Integer;
begin
  Result := False;
  if not EndEdit then
    Exit;
  Row := FPicture.Row;
  Column := FPicture.Column;
  Result := FDocument.FindText(SheetIndex, Text, Backward, Row, Column);
  if Result then
    SelectCell(Row, Column);
end;

function TSheetView.ReplaceAll(const Text, Replacement: string): Integer;
var
  Areas: TCellAreas;
begin
  Result := 0;
  if not EndEdit then
    Exit;
  { One cell means the whole sheet }
  Areas := Copy(FPicture.Areas);
  if (Length(Areas) = 1) and SameArea(Areas[0], FPicture.WholeCell(FPicture.Row,
    FPicture.Column)) then
    Areas[0] := Sheet.UsedArea;
  try
    Result := FDocument.ReplaceText(SheetIndex, Areas, Text, Replacement);
  except
    on E: Exception do
      Report(E);
  end;
end;

function TSheetView.Replace(const Text, Replacement: string): Boolean;
var
  Areas: TCellAreas;
begin
  Result := False;
  if not EndEdit then
    Exit;
  SetLength(Areas, 1);
  Areas[0] := CellArea(FPicture.Row, FPicture.Column, FPicture.Row, FPicture.Column);
  try
    Result := FDocument.ReplaceText(SheetIndex, Areas, Text, Replacement) > 0;
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.Undo;
var
  Index: Integer;
  Area: TCellArea;
begin
  if not EndEdit(False) or not FDocument.CanUndo then
    Exit;
  FDocument.Undo(Index, Area);
  SheetIndex := Index;
  SelectArea(Area);
end;

procedure TSheetView.Redo;
var
  Index: Integer;
  Area: TCellArea;
begin
  if not EndEdit(False) or not FDocument.CanRedo then
    Exit;
  FDocument.Redo(Index, Area);
  SheetIndex := Index;
  SelectArea(Area);
end;

{ Sheets }

procedure TSheetView.AddSheet;
begin
  if not EndEdit then
    Exit;
  try
    SheetIndex := FDocument.AddSheet;
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.RenameSheet(const Name: string);
begin
  if not EndEdit then
    Exit;
  try
    FDocument.RenameSheet(SheetIndex, Name);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.DeleteSheet;
begin
  if not EndEdit then
    Exit;
  try
    FDocument.DeleteSheet(SheetIndex);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.StepSheet(Step: Integer);
var
  Index: Integer;
begin
  Index := SheetIndex + Step;
  while (Index >= 0) and (Index < FDocument.SheetCount) and FDocument[Index].State.Hidden do
    Inc(Index, Step);
  if (Index >= 0) and (Index < FDocument.SheetCount) then
    SheetIndex := Index;
end;

procedure TSheetView.MoveSheet(Step: Integer);
var
  Target: Integer;
begin
  if not EndEdit then
    Exit;
  Target := SheetIndex + Step;
  { Over sheets that are hidden }
  while (Target > 0) and (Target < FDocument.SheetCount - 1) and FDocument[Target].State.Hidden do
    Inc(Target, Step);
  if (Target < 0) or (Target >= FDocument.SheetCount) then
    Exit;
  try
    FDocument.MoveSheet(SheetIndex, Target);
    SheetIndex := Target;
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.HideSheet;
begin
  if not EndEdit then
    Exit;
  try
    FDocument.HideSheet(SheetIndex, True);
  except
    on E: Exception do
      Report(E);
  end;
end;

procedure TSheetView.ShowSheet(Index: Integer);
begin
  if not EndEdit then
    Exit;
  try
    FDocument.HideSheet(Index, False);
    SheetIndex := Index;
  except
    on E: Exception do
      Report(E);
  end;
end;

{ Drawing }

procedure TSheetView.Draw(ACanvas: TVectorCanvas);
var
  R: TRect;
begin
  if not Sheet.State.IsWorksheet then
  begin
    ACanvas.Font := Font;
    DrawBox(ACanvas, 0, 0, Width, Height, 0, UiSurface);
    DrawLabel(ACanvas, 24, 32, '차트만 있는 시트입니다. 이 버전에서는 보이지 않지만 파일에는 그대로 ' +
      '남습니다.', 13, UiSecondary);
    Exit;
  end;
  FPicture.Draw(ACanvas, Canvas.Context);
  if FAction = tsColumnSize then
    DrawBox(ACanvas, FSizeEdge, 0, 1, Height, 0, UiAccent)
  else if FAction = tsRowSize then
    DrawBox(ACanvas, 0, FSizeEdge, Width, 1, 0, UiAccent);
  if FEditing then
  begin
    { A frame around the field, which can be larger than the cell }
    R := FMemo.BoundsRect;
    DrawBox(ACanvas, R.Left - 2, R.Top - 2, R.Right - R.Left + 4, R.Bottom - R.Top + 4, 0,
      clWhite, UiAccent, 2);
    if Canvas.Context = nil then
      DrawLabel(ACanvas, R.Left + 3, (R.Top + R.Bottom) / 2, FMemo.Text, 14 * Scale, UiText);
  end;
  if FComposition <> '' then
  begin
    R := FPicture.CellRect(FPicture.Row, FPicture.Column);
    ACanvas.Font := Font;
    DrawBox(ACanvas, R.Left + 1, R.Top + 1, R.Right - R.Left - 3, R.Bottom - R.Top - 3, 0,
      clWhite);
    DrawLabel(ACanvas, R.Left + 3 * Scale, (R.Top + R.Bottom) / 2, FComposition,
      Look.FontSize * 4 / 3 * Scale, UiText);
    DrawBox(ACanvas, R.Left + 3 * Scale, R.Bottom - 4, ACanvas.TextWidth(FComposition), 1, 0,
      UiText);
  end;
end;

procedure TSheetView.Paint;
var
  Drawing: TVectorCanvas;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Draw(Drawing);
    { The corner between the bars }
    DrawBox(Drawing, ViewWidth, ViewHeight, ClientWidth - ViewWidth, ClientHeight - ViewHeight, 0,
      UiSubtle);
  finally
    Drawing.Free;
  end;
end;

end.
