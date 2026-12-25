{ Shows a page of a diagram and lets it be edited with the mouse and the keyboard. The document is
  in Office.Drawio.Document, and what it looks like in Office.Drawio.Picture. }
unit Office.DiagramView;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.Menus,
  Vcl.VectorGraphics, Office.Drawio.Style, Office.Drawio.Document, Office.Drawio.Layout,
  Office.Drawio.Picture;

type
  { What the mouse does while its button is down }
  TDiagramAction = (daNone, daPan, daBand, daMove, daResize, daConnect, daEnd, daPoint, daLabel);

  TDiagramSide = (dsLeft, dsCenter, dsRight, dsTop, dsMiddle, dsBottom);

  TOfficeDiagramView = class(TCustomControl)
  private
    FAction: TDiagramAction;
    { The mouse was moved far enough to mean it. }
    FMoved: Boolean;
    FCell: string;
    FDocument: TDiagramDocument;
    FDownX, FDownY, FOldX, FOldY: Integer;
    FEditedId: string;
    FEndingEdit: Boolean;
    FFitting: Boolean;
    { Which handle, point or arrow is dragged }
    FHandle: Integer;
    FHover: string;
    FMemo: TMemo;
    FOffsetX, FOffsetY: Double;
    FOutsideColor: TColor;
    FPasteCount: Integer;
    FPicture: TDiagramPicture;
    { A click on something that was selected already may still select what is within it. }
    FPickLater: string;
    { And one with Shift takes it out of the selection. }
    FDropLater: string;
    FPoints: TDiagramPoints;
    FResized: TDiagramRect;
    FScale: Double;
    FShift: TDiagramPoint;
    FShowsGrid: Boolean;
    FSpaceDown: Boolean;
    FOnChange, FOnSelect, FOnZoom: TNotifyEvent;
    function AddFrom(const Id: string; X, Y: Double; const Target: string): string;
    procedure Adopt(ADocument: TDiagramDocument);
    procedure DocumentChanged(Sender: TObject);
    procedure DrawGrid(Canvas: TVectorCanvas);
    procedure DrawPreview(Canvas: TVectorCanvas);
    procedure DrawSelection(Canvas: TVectorCanvas);
    procedure Frame(Canvas: TVectorCanvas; const Box: TDiagramRect; Turn: Double);
    procedure Knob(Canvas: TVectorCanvas; X, Y: Double; Round: Boolean; Fill: TColor);
    function FindArrow(X, Y: Integer): Integer;
    function FindHandle(X, Y: Integer): Integer;
    { The points of the selected line that can be dragged. Those between two others have odd
      numbers. }
    function LineHandles(Place: TCellPlace): TDiagramPoints;
    function FindFold(X, Y: Double): string;
    function GetEditing: Boolean;
    function GetGridSize: Double;
    function GetPageIndex: Integer;
    function GetSelected: TDiagramCell;
    function GetSelectionCount: Integer;
    { Those of the selection that are not within others of it }
    function Tops: TCellIds;
    { The box around these cells }
    function BoxOf(const Ids: TCellIds; out Box: TDiagramRect): Boolean;
    function CanChange(const Id, Key: string): Boolean;
    procedure FinishBand;
    procedure FinishMove(FreeMove: Boolean);
    function IsBelow(const Id, Above: string): Boolean;
    function IsContainer(Cell: TDiagramCell): Boolean;
    function ContainerAt(X, Y: Double; const Without: TCellIds): string;
    procedure MemoExit(Sender: TObject);
    procedure MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure MoveCell(const Id: string; DX, DY: Double);
    procedure PlaceMemo;
    procedure Resizing(X, Y: Double; Free, KeepShape: Boolean);
    procedure SelectionChanged;
    procedure SetPageIndex(Value: Integer);
    procedure SetScale(Value: Double);
    procedure SetShowsGrid(Value: Boolean);
    function Snap(Value: Double): Double;
    { The cell that a click at this one selects: the group around it, unless it is open already }
    function TargetOf(Place: TCellPlace): string;
    function ToPageX(X: Double): Double;
    function ToPageY(Y: Double): Double;
    procedure ShiftLine(Cell: TDiagramCell; DX, DY: Double);
  protected
    procedure DblClick; override;
    procedure DoEnter; override;
    procedure DoExit; override;
    function DoMouseWheel(Shift: TShiftState; WheelDelta: Integer; MousePos: TPoint): Boolean; override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure KeyUp(var Key: Word; Shift: TShiftState); override;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseLeave; override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure Paint; override;
    procedure Resize; override;
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;

    { A file that cannot be opened raises EDiagramFile and leaves the diagram as it is. }
    procedure NewDiagram(const PageName: string);
    procedure LoadFromFile(const FileName: string);
    procedure LoadFromBytes(const FileName: string; const Data: TBytes);
    { The name says the format. Writes to a file next to it first, so that the old one stays when
      this fails }
    procedure SaveToFile(const FileName: string);
    function ToSvg: string;
    function ToPng(AScale: Double = 2): TBytes;

    { Adds a shape in the middle of what is seen, or around a point of the page. Returns its id. }
    function AddShape(const Style, Value: string; Width, Height: Double): string; overload;
    function AddShape(const Style, Value: string; Width, Height, X, Y: Double): string; overload;
    function AddLine(const Style: string): string; overload;
    function AddLine(const Style: string; X, Y: Double): string; overload;
    { Changes the start and the end of the selected lines }
    procedure ReverseLines;
    { Connects the two shapes that are selected }
    function ConnectSelected: Boolean;
    { Lines that end at a deleted shape stay, unless WithLines }
    procedure DeleteSelected(WithLines: Boolean = False);
    procedure Duplicate;
    procedure CopyToClipboard;
    procedure CutToClipboard;
    procedure PasteFromClipboard;
    function CanPaste: Boolean;
    procedure SelectAll;
    procedure Select(const Ids: array of string);
    { The next shape in the order of the page }
    procedure SelectNext(Backward: Boolean = False);
    procedure Group;
    procedure Ungroup;
    procedure AlignSelected(Side: TDiagramSide);
    { Puts the same room between them }
    procedure Distribute(Upright: Boolean);
    procedure Reorder(ToFront: Boolean);
    { An empty value takes the key away. }
    procedure SetStyle(const Key, Value: string);
    procedure SetStyles(const Patch: string);
    { The value that all selected cells have, or '' }
    function StyleOf(const Key: string; const Default: string = ''): string;
    { 1 is bold, 2 italic, 4 underlined and 8 struck out. }
    procedure ToggleFont(Bit: Integer);
    function HasFont(Bit: Integer): Boolean;
    procedure Turn(Degrees: Double);
    procedure Fold(const Id: string);
    procedure Nudge(DX, DY: Double);
    procedure Undo;
    procedure Redo;

    procedure EditLabel;
    { Takes the label that is being typed }
    procedure EndEdit(Keep: Boolean = True);

    procedure AddPage(const Name: string);
    procedure DuplicatePage(const Name: string);
    procedure DeletePage;
    procedure RenamePage(const Name: string);

    procedure Zoom(Factor: Double; X, Y: Integer);
    procedure ZoomToFit;
    procedure MakeVisible(const Id: string);
    { A point of the page on the control }
    function ToView(X, Y: Double): TPoint;
    { Turns the selected shapes over: "flipH" or "flipV" }
    procedure Flip(const Key: string);
    function HasSelection: Boolean;
    function IsEdgeSelected: Boolean;

    property Document: TDiagramDocument read FDocument;
    property Editing: Boolean read GetEditing;
    property Action: TDiagramAction read FAction;
    property Memo: TMemo read FMemo;
    property PageIndex: Integer read GetPageIndex write SetPageIndex;
    { Draws what the control shows }
    procedure Draw(Canvas: TVectorCanvas);
    property Picture: TDiagramPicture read FPicture;
    { 1 is the real size }
    property Scale: Double read FScale write SetScale;
    { The only selected cell, or nil }
    property Selected: TDiagramCell read GetSelected;
    property SelectionCount: Integer read GetSelectionCount;
    property GridSize: Double read GetGridSize;
    property ShowsGrid: Boolean read FShowsGrid write SetShowsGrid;
  published
    property Align;
    property Anchors;
    property Enabled;
    property Font;
    { Gives the page round corners and a thin frame. This is the color around them. }
    property OutsideColor: TColor read FOutsideColor write FOutsideColor default clNone;
    property PopupMenu;
    property TabOrder;
    property TabStop default True;
    property Visible;
    { The diagram has changed }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    { Something else is selected, or another page is shown }
    property OnSelect: TNotifyEvent read FOnSelect write FOnSelect;
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
  end;

implementation

uses
  Math, System.UITypes, Vcl.Clipbrd, Office.Ui, Office.FieldUndo;

const
  SmallestScale = 0.05;
  LargestScale = 8;
  AccentColor = TColor($CA3843);
  GridColor = TColor($EFEDEB);
  StrongGridColor = TColor($E0DCD9);
  { How far the mouse moves before it drags }
  DragDistance = 4;
  { Half of a handle, and how far off a click may be }
  HandleSize = 4;
  HandleReach = 7;
  { How far the arrows for connecting are from the shape }
  ArrowDistance = 18;
  ArrowReach = 9;
  FoldSize = 9;
  FoldInset = 4;
  TextStyle = 'text;html=1;align=center;verticalAlign=middle;whiteSpace=wrap;rounded=0;';

constructor TOfficeDiagramView.Create(AOwner: TComponent);
begin
  FScale := 1;
  FOutsideColor := clNone;
  FShowsGrid := True;
  FPicture := TDiagramPicture.Create;
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  FMemo := TMemo.Create(Self);
  FMemo.Visible := False;
  FMemo.ParentFont := False;
  FMemo.TabStop := False;
  FMemo.WantReturns := True;
  FMemo.WantTabs := True;
  FMemo.OnExit := MemoExit;
  FMemo.OnKeyDown := MemoKeyDown;
  InsertInternal(FMemo);
  SetBounds(0, 0, 480, 320);
  NewDiagram('Page-1');
end;

destructor TOfficeDiagramView.Destroy;
begin
  { The memo tells that it is left when it goes. }
  if FMemo <> nil then
    FMemo.OnExit := nil;
  inherited Destroy;
  { The picture knows cells of the document. }
  FPicture.Free;
  FDocument.Free;
end;

{ Files }

procedure TOfficeDiagramView.Adopt(ADocument: TDiagramDocument);
begin
  EndEdit(False);
  FPicture.Build(ADocument.Page);
  FDocument.Free;
  FDocument := ADocument;
  FDocument.OnChange := DocumentChanged;
  FAction := daNone;
  FHover := '';
  ZoomToFit;
  SelectionChanged;
end;

procedure TOfficeDiagramView.NewDiagram(const PageName: string);
begin
  Adopt(TDiagramDocument.CreateNew(PageName));
end;

procedure TOfficeDiagramView.LoadFromBytes(const FileName: string; const Data: TBytes);
begin
  Adopt(TDiagramDocument.CreateFrom(FileName, Data));
end;

procedure TOfficeDiagramView.LoadFromFile(const FileName: string);
var
  Stream: TBytesStream;
begin
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(FileName);
    LoadFromBytes(FileName, Copy(Stream.Bytes, 0, Stream.Size));
  finally
    Stream.Free;
  end;
end;

procedure TOfficeDiagramView.SaveToFile(const FileName: string);
var
  Data: TBytes;
  First: TDiagramPicture;
  Stream: TFileStream;
  Partial, Text: string;
begin
  EndEdit;
  { Another name for a file means the format that it says. }
  FDocument.Format := DiagramFormatOf(FileName);
  if FDocument.Format in [dfNone, dfVisio] then
    FDocument.Format := dfDrawio;
  if FDocument.Format in [dfSvg, dfPng] then
  begin
    { The picture shows the first page, and all of them are in it. }
    First := TDiagramPicture.Create;
    try
      First.Build(FDocument[0]);
      if FDocument.Format = dfPng then
        Data := PutIntoPng(First.ToPng(2), FDocument.ToXml)
      else
      begin
        Text := First.ToSvg(FDocument.ToXml);
        SetLength(Data, Length(Text));
        Move(Text[1], Data[0], Length(Text));
      end;
    finally
      First.Free;
    end;
  end
  else
    Data := FDocument.ToBytes;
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

function TOfficeDiagramView.ToSvg: string;
begin
  EndEdit;
  Result := FPicture.ToSvg;
end;

function TOfficeDiagramView.ToPng(AScale: Double): TBytes;
begin
  EndEdit;
  Result := FPicture.ToPng(AScale);
end;

{ The state }

procedure TOfficeDiagramView.DocumentChanged(Sender: TObject);
var
  Kept: TCellIds;
  Id: string;
begin
  FPicture.Build(FDocument.Page);
  Kept := nil;
  for Id in FDocument.Selection do
    if FPicture.Layout.Find(Id) <> nil then
      AddId(Kept, Id);
  FDocument.Selection := Kept;
  if FPicture.Layout.Find(FHover) = nil then
    FHover := '';
  Invalidate;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TOfficeDiagramView.SelectionChanged;
begin
  Invalidate;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

function TOfficeDiagramView.GetEditing: Boolean;
begin
  Result := FEditedId <> '';
end;

function TOfficeDiagramView.GetGridSize: Double;
begin
  Result := FDocument.Page.ModelNumber('gridSize', 10);
  if (Result < 1) or (Result > 1000) then
    Result := 10;
end;

function TOfficeDiagramView.GetPageIndex: Integer;
begin
  Result := FDocument.PageIndex;
end;

function TOfficeDiagramView.GetSelected: TDiagramCell;
begin
  Result := nil;
  if Length(FDocument.Selection) = 1 then
    Result := FDocument.Page.Find(FDocument.Selection[0]);
end;

function TOfficeDiagramView.GetSelectionCount: Integer;
begin
  Result := Length(FDocument.Selection);
end;

function TOfficeDiagramView.HasSelection: Boolean;
begin
  Result := FDocument.Selection <> nil;
end;

function TOfficeDiagramView.IsEdgeSelected: Boolean;
begin
  Result := (Selected <> nil) and (Selected.Kind = ckEdge);
end;

procedure TOfficeDiagramView.SetShowsGrid(Value: Boolean);
begin
  FShowsGrid := Value;
  Invalidate;
end;

procedure TOfficeDiagramView.Select(const Ids: array of string);
var
  List: TCellIds;
  I: Integer;
begin
  EndEdit;
  List := nil;
  for I := 0 to High(Ids) do
    if (FPicture.Layout.Find(Ids[I]) <> nil) and not HasId(List, Ids[I]) then
      AddId(List, Ids[I]);
  FDocument.Selection := List;
  SelectionChanged;
end;

procedure TOfficeDiagramView.SelectAll;
var
  List: TCellIds;
  I: Integer;
begin
  EndEdit;
  List := nil;
  for I := 0 to FPicture.Count - 1 do
    if (FPicture[I].Place.Parent = nil) and CanChange(FPicture[I].Place.Cell.Id, 'selectable') then
      AddId(List, FPicture[I].Place.Cell.Id);
  FDocument.Selection := List;
  SelectionChanged;
end;

procedure TOfficeDiagramView.SelectNext(Backward: Boolean);
var
  I, At, Step: Integer;
begin
  if FPicture.Count = 0 then Exit;
  At := -1;
  if HasSelection then
    for I := 0 to FPicture.Count - 1 do
      if FPicture[I].Place.Cell.Id = FDocument.Selection[0] then
        At := I;
  Step := 1;
  if Backward then
    Step := -1;
  if (At < 0) and Backward then
    At := FPicture.Count;
  At := (At + Step + FPicture.Count) mod FPicture.Count;
  Select([FPicture[At].Place.Cell.Id]);
  MakeVisible(FDocument.Selection[0]);
end;

function TOfficeDiagramView.IsBelow(const Id, Above: string): Boolean;
var
  Cell: TDiagramCell;
  Steps: Integer;
begin
  Cell := FDocument.Page.Find(Id);
  { A file can say that two cells are within each other. }
  Steps := 0;
  while (Cell <> nil) and (Steps < 1000) do
  begin
    if Cell.Parent = Above then Exit(True);
    Cell := FDocument.Page.Find(Cell.Parent);
    Inc(Steps);
  end;
  Result := False;
end;

function TOfficeDiagramView.Tops: TCellIds;
var
  Id, Other: string;
  Inside: Boolean;
begin
  Result := nil;
  for Id in FDocument.Selection do
  begin
    Inside := False;
    for Other in FDocument.Selection do
      Inside := Inside or (Other <> Id) and IsBelow(Id, Other);
    if not Inside then
      AddId(Result, Id);
  end;
end;

{ Cells and layers can be locked, and styles can forbid single things. }
function TOfficeDiagramView.CanChange(const Id, Key: string): Boolean;
var
  Cell: TDiagramCell;
begin
  Cell := FDocument.Page.Find(Id);
  if Cell = nil then Exit(False);
  if FDocument.Page.IsLayer(FDocument.Page.Find(Cell.Parent)) and
    (StyleValue(FDocument.Page.Find(Cell.Parent).Style, 'locked') = '1') then
    Exit(False);
  if Key = 'selectable' then Exit(True);
  Result := (StyleValue(Cell.Style, 'locked') <> '1') and (StyleValue(Cell.Style, Key, '1') <> '0');
end;

function TOfficeDiagramView.IsContainer(Cell: TDiagramCell): Boolean;
var
  Name: string;
begin
  if (Cell = nil) or (Cell.Kind <> ckVertex) then Exit(False);
  Name := StyleValue(Cell.Style, 'container');
  if Name <> '' then Exit(Name = '1');
  Name := Cell.Look.Text('shape');
  Result := (Name = 'swimlane') or (Name = 'table');
end;

function TOfficeDiagramView.TargetOf(Place: TCellPlace): string;
var
  Above: TCellPlace;
begin
  Result := '';
  if Place = nil then Exit;
  if not CanChange(Place.Cell.Id, 'selectable') then Exit;
  Above := Place.Parent;
  while (Above <> nil) and not Above.IsEdge and not IsContainer(Above.Cell) and
    not HasId(FDocument.Selection, Place.Cell.Id) and
    not HasId(FDocument.Selection, Above.Cell.Id) and (Above.Cell.Kind = ckVertex) do
  begin
    { Cells beside the selected one are open as well. }
    if (Length(FDocument.Selection) = 1) and (Selected <> nil) and
      (Selected.Parent = Above.Cell.Id) then Break;
    Place := Above;
    Above := Place.Parent;
  end;
  Result := Place.Cell.Id;
end;

function TOfficeDiagramView.BoxOf(const Ids: TCellIds; out Box: TDiagramRect): Boolean;
var
  Id: string;
  Place: TCellPlace;
begin
  Result := False;
  Box := DiagramRect(0, 0, 0, 0);
  for Id in Ids do
  begin
    Place := FPicture.Layout.Find(Id);
    if (Place = nil) or Place.IsEdge and not Place.Placed then Continue;
    if Result then
      Box := JoinRects(Box, Place.Bounds)
    else
      Box := Place.Bounds;
    Result := True;
  end;
end;

{ Editing }

function TOfficeDiagramView.Snap(Value: Double): Double;
begin
  Result := Value;
  if FShowsGrid then
    Result := RoundUp(Value / GridSize) * GridSize;
end;

function TOfficeDiagramView.AddShape(const Style, Value: string; Width, Height: Double): string;
var
  X, Y, Column, Row, Distance, Best: Double;

  { Whether a shape lies there already, with a little room around it }
  function IsTaken(Left, Top: Double): Boolean;
  var
    I: Integer;
  begin
    for I := 0 to FPicture.Count - 1 do
      with FPicture[I].Place do
        if not IsEdge and (Left < Box.X + Box.Width + GridSize) and
          (Left + Width + GridSize > Box.X) and (Top < Box.Y + Box.Height + GridSize) and
          (Top + Height + GridSize > Box.Y) then Exit(True);
    Result := False;
  end;

  { Whether another shape begins right there }
  function IsCovered(Left, Top: Double): Boolean;
  var
    I: Integer;
  begin
    for I := 0 to FPicture.Count - 1 do
      with FPicture[I].Place do
        if not IsEdge and (Abs(Box.X - Left) < 1) and (Abs(Box.Y - Top) < 1) then Exit(True);
    Result := False;
  end;

var
  MiddleX, MiddleY, Step: Double;
begin
  MiddleX := Snap(ToPageX(ClientWidth / 2) - Width / 2);
  MiddleY := Snap(ToPageY(ClientHeight / 2) - Height / 2);
  X := MiddleX;
  Y := MiddleY;
  if IsTaken(X, Y) then
  begin
    { The nearest free place that can be seen }
    Best := -1;
    Step := Max(2 * GridSize, ClientWidth / FScale / 60);
    Row := Snap(ToPageY(0)) + GridSize;
    while Row + Height < ToPageY(ClientHeight) do
    begin
      Column := Snap(ToPageX(0)) + GridSize;
      while Column + Width < ToPageX(ClientWidth) do
      begin
        Distance := Sqr(Column - MiddleX) + Sqr(Row - MiddleY);
        if ((Best < 0) or (Distance < Best)) and not IsTaken(Column, Row) then
        begin
          Best := Distance;
          X := Column;
          Y := Row;
        end;
        Column := Column + Step;
      end;
      Row := Row + Step;
    end;
    { No room: at least not right on another one }
    if Best < 0 then
      while IsCovered(X, Y) do
      begin
        X := X + 2 * GridSize;
        Y := Y + 2 * GridSize;
      end;
  end;
  Result := AddShape(Style, Value, Width, Height, X + Width / 2, Y + Height / 2);
end;

function TOfficeDiagramView.AddShape(const Style, Value: string; Width, Height, X, Y: Double): string;
var
  Target: string;
  Place: TCellPlace;
begin
  EndEdit;
  X := Snap(X - Width / 2);
  Y := Snap(Y - Height / 2);
  FDocument.BeginEdit;
  try
    Target := ContainerAt(X + Width / 2, Y + Height / 2, nil);
    Place := FPicture.Layout.Find(Target);
    if Place = nil then
      Target := FDocument.NeedLayer
    else
    begin
      X := X - Place.OriginX;
      Y := Y - Place.OriginY;
    end;
    Result := FDocument.AddVertex(Target, Value, Style, X, Y, Width, Height);
    FDocument.Selection := nil;
    AddId(FDocument.Selection, Result);
  finally
    FDocument.EndEdit;
  end;
  SelectionChanged;
end;

function TOfficeDiagramView.AddLine(const Style: string): string;
begin
  Result := AddLine(Style, ToPageX(ClientWidth / 2), ToPageY(ClientHeight / 2));
end;

function TOfficeDiagramView.AddLine(const Style: string; X, Y: Double): string;
begin
  EndEdit;
  X := Snap(X);
  Y := Snap(Y);
  FDocument.BeginEdit;
  try
    Result := FDocument.AddEdge(FDocument.NeedLayer, '', Style, '', '');
    FDocument.SetEnd(Result, True, X - 50, Y + 30);
    FDocument.SetEnd(Result, False, X + 50, Y - 30);
    FDocument.Selection := nil;
    AddId(FDocument.Selection, Result);
  finally
    FDocument.EndEdit;
  end;
  SelectionChanged;
end;

procedure TOfficeDiagramView.ReverseLines;
var
  Id, Source, Target, Style: string;
  Cell: TDiagramCell;
  Points, Turned: TDiagramPoints;
  First, Last: TDiagramPoint;
  HasFirst, HasLast: Boolean;
  I: Integer;

  { The places where a line leaves its shapes change as well. }
  procedure Swap(const One, Other: string);
  var
    Value: string;
  begin
    Value := StyleValue(Style, One);
    Style := WithStyle(Style, One, StyleValue(Style, Other));
    Style := WithStyle(Style, Other, Value);
  end;

  procedure PutEnd(AtSource: Boolean; const Shape: string; HasPoint: Boolean;
    const Point: TDiagramPoint);
  begin
    if Shape <> '' then
      FDocument.Connect(Id, AtSource, Shape)
    else if HasPoint then
      FDocument.SetEnd(Id, AtSource, Point.X, Point.Y);
  end;

begin
  EndEdit;
  FDocument.BeginEdit;
  try
    for Id in FDocument.Selection do
    begin
      Cell := FDocument.Page.Find(Id);
      if Cell.Kind <> ckEdge then Continue;
      Source := Cell.Source;
      Target := Cell.Target;
      Style := Cell.Style;
      First := Cell.SourcePoint;
      Last := Cell.TargetPoint;
      HasFirst := Cell.HasSourcePoint;
      HasLast := Cell.HasTargetPoint;
      Points := Copy(Cell.Points);
      SetLength(Turned, Length(Points));
      for I := 0 to High(Points) do
        Turned[I] := Points[High(Points) - I];
      Swap('exitX', 'entryX');
      Swap('exitY', 'entryY');
      Swap('exitDx', 'entryDx');
      Swap('exitDy', 'entryDy');
      PutEnd(True, Target, HasLast, Last);
      PutEnd(False, Source, HasFirst, First);
      if Points <> nil then
        FDocument.SetPoints(Id, Turned);
      FDocument.SetStyle(Id, Style);
    end;
  finally
    FDocument.EndEdit;
  end;
end;

function TOfficeDiagramView.ConnectSelected: Boolean;
var
  Id, First, Second, Parent: string;
begin
  EndEdit;
  First := '';
  Second := '';
  for Id in FDocument.Selection do
    if FDocument.Page.Find(Id).Kind = ckVertex then
      if First = '' then
        First := Id
      else if Second = '' then
        Second := Id
      else
        Exit(False);
  if Second = '' then Exit(False);
  FDocument.BeginEdit;
  try
    Parent := FDocument.NeedLayer;
    if FDocument.Page.Find(First).Parent = FDocument.Page.Find(Second).Parent then
      Parent := FDocument.Page.Find(First).Parent;
    Id := FDocument.AddEdge(Parent, '', EdgeStyleText, First, Second);
    FDocument.Selection := nil;
    AddId(FDocument.Selection, Id);
  finally
    FDocument.EndEdit;
  end;
  SelectionChanged;
  Result := True;
end;

{ Draws a line from a shape to another one, to a new one like it, or to a point }
function TOfficeDiagramView.AddFrom(const Id: string; X, Y: Double; const Target: string): string;
var
  From: TCellPlace;
  Cell: TDiagramCell;
  New, Parent: string;
  Origin: TDiagramPoint;
begin
  From := FPicture.Layout.Find(Id);
  Cell := From.Cell;
  Parent := Cell.Parent;
  Origin := DiagramPoint(0, 0);
  if (From.Parent <> nil) and not From.Parent.IsEdge then
    Origin := DiagramPoint(From.Parent.OriginX, From.Parent.OriginY)
  else
    Parent := FDocument.NeedLayer;
  FDocument.BeginEdit;
  try
    New := Target;
    if New = '' then
      New := FDocument.AddVertex(Parent, '', Cell.Style, Snap(X - Cell.Width / 2) - Origin.X,
        Snap(Y - Cell.Height / 2) - Origin.Y, Cell.Width, Cell.Height)
    else if FDocument.Page.Find(Target).Parent <> Parent then
      Parent := FDocument.NeedLayer;
    Result := FDocument.AddEdge(Parent, '', EdgeStyleText, Id, New);
    FDocument.Selection := nil;
    if Target = '' then
      AddId(FDocument.Selection, New)
    else
      AddId(FDocument.Selection, Result);
  finally
    FDocument.EndEdit;
  end;
  SelectionChanged;
end;

procedure TOfficeDiagramView.DeleteSelected(WithLines: Boolean);
var
  Gone: TCellIds;
  Each: TDiagramCell;
  Place: TCellPlace;
  Origin: TDiagramPoint;
  Id: string;
  I: Integer;

  function IsGone(const AId: string): Boolean;
  var
    Other: string;
  begin
    if AId = '' then Exit(False);
    for Other in Gone do
      if (Other = AId) or IsBelow(AId, Other) then Exit(True);
    Result := False;
  end;

begin
  EndEdit;
  Gone := nil;
  for Id in FDocument.Selection do
    if CanChange(Id, 'deletable') then
      AddId(Gone, Id);
  if Gone = nil then Exit;
  FDocument.BeginEdit;
  try
    for I := FDocument.Page.Count - 1 downto 0 do
    begin
      Each := FDocument.Page[I];
      if (Each.Kind <> ckEdge) or IsGone(Each.Id) or
        not (IsGone(Each.Source) or IsGone(Each.Target)) then Continue;
      if WithLines then
      begin
        AddId(Gone, Each.Id);
        Continue;
      end;
      { The line stays where it ends now. }
      Place := FPicture.Layout.Find(Each.Id);
      if (Place = nil) or not Place.Placed then Continue;
      Origin := DiagramPoint(0, 0);
      if Place.Parent <> nil then
        Origin := DiagramPoint(Place.Parent.OriginX, Place.Parent.OriginY);
      Id := Each.Id;
      if IsGone(Each.Source) then
        FDocument.SetEnd(Id, True, Place.Points[0].X - Origin.X, Place.Points[0].Y - Origin.Y);
      if IsGone(FDocument.Page.Find(Id).Target) then
        FDocument.SetEnd(Id, False, Place.Points[High(Place.Points)].X - Origin.X,
          Place.Points[High(Place.Points)].Y - Origin.Y);
    end;
    FDocument.RemoveCells(Gone);
    FDocument.Selection := nil;
  finally
    FDocument.EndEdit;
  end;
  SelectionChanged;
end;

procedure TOfficeDiagramView.Duplicate;
var
  Ids, Copies: TCellIds;
  Id, Parent: string;
begin
  EndEdit;
  Ids := Tops;
  if Ids = nil then Exit;
  FDocument.BeginEdit;
  try
    { Together, so that lines among them join the copies }
    Parent := FDocument.Page.Find(Ids[0]).Parent;
    for Id in Ids do
      if FDocument.Page.Find(Id).Parent <> Parent then
        Parent := FDocument.NeedLayer;
    Copies := FDocument.CopyCells(FDocument.Page, Ids, Parent, GridSize, GridSize);
    FDocument.Selection := Copies;
  finally
    FDocument.EndEdit;
  end;
  SelectionChanged;
end;

procedure TOfficeDiagramView.CopyToClipboard;
begin
  EndEdit;
  if not HasSelection then Exit;
  Clipboard.AsText := FDocument.CellsToXml(Tops);
  FPasteCount := 0;
end;

procedure TOfficeDiagramView.CutToClipboard;
begin
  CopyToClipboard;
  DeleteSelected;
end;

function TOfficeDiagramView.CanPaste: Boolean;
begin
  Result := Clipboard.AsText <> '';
end;

procedure TOfficeDiagramView.PasteFromClipboard;
const
  LongestText = 10000;
var
  Text: string;
  Ids: TCellIds;
begin
  EndEdit;
  if not CanPaste then Exit;
  Text := Clipboard.AsText;
  if Trim(Text) = '' then Exit;
  Inc(FPasteCount);
  FDocument.BeginEdit;
  try
    Ids := FDocument.PasteXml(Text, FDocument.NeedLayer, FPasteCount * GridSize,
      FPasteCount * GridSize);
    if Ids <> nil then
      FDocument.Selection := Ids;
  finally
    FDocument.EndEdit;
  end;
  if (Ids = nil) and (Length(Text) <= LongestText) then
    AddShape(TextStyle, TextToHtml(Trim(Text)), 160, 40);
  SelectionChanged;
end;

procedure TOfficeDiagramView.ShiftLine(Cell: TDiagramCell; DX, DY: Double);
var
  Points: TDiagramPoints;
  First, Last: TDiagramPoint;
  HasFirst, HasLast: Boolean;
  Id: string;
  I: Integer;
begin
  { The cell is made anew with the first change. }
  Id := Cell.Id;
  Points := Copy(Cell.Points);
  First := Cell.SourcePoint;
  Last := Cell.TargetPoint;
  HasFirst := Cell.HasSourcePoint and (Cell.Source = '');
  HasLast := Cell.HasTargetPoint and (Cell.Target = '');
  for I := 0 to High(Points) do
    Points[I] := DiagramPoint(Points[I].X + DX, Points[I].Y + DY);
  if Points <> nil then
    FDocument.SetPoints(Id, Points);
  if HasFirst then
    FDocument.SetEnd(Id, True, First.X + DX, First.Y + DY);
  if HasLast then
    FDocument.SetEnd(Id, False, Last.X + DX, Last.Y + DY);
end;

procedure TOfficeDiagramView.MoveCell(const Id: string; DX, DY: Double);
var
  Cell: TDiagramCell;
begin
  Cell := FDocument.Page.Find(Id);
  if (Cell = nil) or (DX = 0) and (DY = 0) then Exit;
  if Cell.Kind = ckEdge then
    ShiftLine(Cell, DX, DY)
  else if Cell.Relative then
    FDocument.SetOffset(Id, Cell.OffsetX + DX, Cell.OffsetY + DY)
  else
    FDocument.SetPlace(Id, Cell.X + DX, Cell.Y + DY);
end;

procedure TOfficeDiagramView.Nudge(DX, DY: Double);
var
  Id: string;
begin
  EndEdit;
  FDocument.BeginEdit;
  try
    for Id in Tops do
      if CanChange(Id, 'movable') then
        MoveCell(Id, DX, DY);
  finally
    FDocument.EndEdit;
  end;
end;

procedure TOfficeDiagramView.Group;
var
  Ids: TCellIds;
  Box: TDiagramRect;
  Id, New, Parent: string;
  Origin: TDiagramPoint;
  Place: TCellPlace;
begin
  EndEdit;
  Ids := Tops;
  if (Length(Ids) < 2) or not BoxOf(Ids, Box) then Exit;
  Parent := FDocument.Page.Find(Ids[0]).Parent;
  for Id in Ids do
    if FDocument.Page.Find(Id).Parent <> Parent then Exit;
  Origin := DiagramPoint(0, 0);
  Place := FPicture.Layout.Find(Parent);
  if Place <> nil then
  begin
    if Place.IsEdge then Exit;
    Origin := DiagramPoint(Place.OriginX, Place.OriginY);
  end;
  FDocument.BeginEdit;
  try
    New := FDocument.AddVertex(Parent, '', 'group', Box.X - Origin.X, Box.Y - Origin.Y, Box.Width,
      Box.Height);
    for Id in Ids do
    begin
      FDocument.SetParent(Id, New);
      MoveCell(Id, Origin.X - Box.X, Origin.Y - Box.Y);
    end;
    FDocument.Selection := nil;
    AddId(FDocument.Selection, New);
  finally
    FDocument.EndEdit;
  end;
  SelectionChanged;
end;

procedure TOfficeDiagramView.Ungroup;
var
  Id, Child: string;
  Cell: TDiagramCell;
  Parent, Style: string;
  X, Y: Double;
  Children, Free, Empty: TCellIds;
begin
  EndEdit;
  Free := nil;
  Empty := nil;
  FDocument.BeginEdit;
  try
    for Id in Tops do
    begin
      Cell := FDocument.Page.Find(Id);
      Children := FDocument.Page.ChildrenOf(Id);
      if (Cell.Kind <> ckVertex) or Cell.Relative or (Children = nil) then
      begin
        AddId(Free, Id);
        Continue;
      end;
      Parent := Cell.Parent;
      Style := Cell.Style;
      X := Cell.X;
      Y := Cell.Y;
      for Child in Children do
      begin
        if FDocument.Page.Find(Child).Relative and
          (FDocument.Page.Find(Child).Kind = ckVertex) then Continue;
        FDocument.SetParent(Child, Parent);
        MoveCell(Child, X, Y);
        AddId(Free, Child);
      end;
      { A shape that held others stays, but a mere group is gone. }
      if (Style = 'group') or (Copy(Style, 1, 6) = 'group;') then
        AddId(Empty, Id)
      else
        AddId(Free, Id);
    end;
    if Empty <> nil then
      FDocument.RemoveCells(Empty);
    FDocument.Selection := Free;
  finally
    FDocument.EndEdit;
  end;
  SelectionChanged;
end;

procedure TOfficeDiagramView.AlignSelected(Side: TDiagramSide);
var
  Ids, Shapes: TCellIds;
  Id: string;
  Box, Own: TDiagramRect;
  DX, DY: Double;
begin
  EndEdit;
  Ids := Tops;
  Shapes := nil;
  for Id in Ids do
    if (FDocument.Page.Find(Id).Kind = ckVertex) and CanChange(Id, 'movable') then
      AddId(Shapes, Id);
  if (Length(Shapes) < 2) or not BoxOf(Shapes, Box) then Exit;
  FDocument.BeginEdit;
  try
    for Id in Shapes do
    begin
      { The layout stays as it was until the edit ends. }
      Own := FPicture.Layout.Find(Id).Bounds;
      DX := 0;
      DY := 0;
      case Side of
        dsLeft: DX := Box.X - Own.X;
        dsCenter: DX := Box.X + Box.Width / 2 - Own.X - Own.Width / 2;
        dsRight: DX := Box.X + Box.Width - Own.X - Own.Width;
        dsTop: DY := Box.Y - Own.Y;
        dsMiddle: DY := Box.Y + Box.Height / 2 - Own.Y - Own.Height / 2;
        dsBottom: DY := Box.Y + Box.Height - Own.Y - Own.Height;
      end;
      MoveCell(Id, DX, DY);
    end;
  finally
    FDocument.EndEdit;
  end;
end;

procedure TOfficeDiagramView.Distribute(Upright: Boolean);
var
  Shapes: TCellIds;
  Id, Kept: string;
  Box, Own: TDiagramRect;
  Room, At: Double;
  I, J: Integer;

  function StartOf(const AId: string): Double;
  begin
    Result := FPicture.Layout.Find(AId).Bounds.X;
    if Upright then
      Result := FPicture.Layout.Find(AId).Bounds.Y;
  end;

begin
  EndEdit;
  Shapes := nil;
  for Id in Tops do
    if (FDocument.Page.Find(Id).Kind = ckVertex) and CanChange(Id, 'movable') then
      AddId(Shapes, Id);
  if (Length(Shapes) < 3) or not BoxOf(Shapes, Box) then Exit;
  for I := 1 to High(Shapes) do
  begin
    Kept := Shapes[I];
    J := I - 1;
    while (J >= 0) and (StartOf(Shapes[J]) > StartOf(Kept)) do
    begin
      Shapes[J + 1] := Shapes[J];
      Dec(J);
    end;
    Shapes[J + 1] := Kept;
  end;
  Room := Box.Width;
  At := Box.X;
  if Upright then
  begin
    Room := Box.Height;
    At := Box.Y;
  end;
  for Id in Shapes do
    if Upright then
      Room := Room - FPicture.Layout.Find(Id).Bounds.Height
    else
      Room := Room - FPicture.Layout.Find(Id).Bounds.Width;
  Room := Room / High(Shapes);
  FDocument.BeginEdit;
  try
    for Id in Shapes do
    begin
      Own := FPicture.Layout.Find(Id).Bounds;
      if Upright then
      begin
        MoveCell(Id, 0, At - Own.Y);
        At := At + Own.Height + Room;
      end
      else
      begin
        MoveCell(Id, At - Own.X, 0);
        At := At + Own.Width + Room;
      end;
    end;
  finally
    FDocument.EndEdit;
  end;
end;

procedure TOfficeDiagramView.Reorder(ToFront: Boolean);
var
  Ids: TCellIds;
  I, J: Integer;
  Kept: string;
begin
  EndEdit;
  Ids := Tops;
  { In the order of the page, so that they stay so among themselves }
  for I := 1 to High(Ids) do
  begin
    Kept := Ids[I];
    J := I - 1;
    while (J >= 0) and (FDocument.Page.IndexOf(Ids[J]) > FDocument.Page.IndexOf(Kept)) do
    begin
      Ids[J + 1] := Ids[J];
      Dec(J);
    end;
    Ids[J + 1] := Kept;
  end;
  FDocument.BeginEdit;
  try
    if ToFront then
      for I := 0 to High(Ids) do
        FDocument.Reorder(Ids[I], True)
    else
      for I := High(Ids) downto 0 do
        FDocument.Reorder(Ids[I], False);
  finally
    FDocument.EndEdit;
  end;
end;

procedure TOfficeDiagramView.SetStyle(const Key, Value: string);
var
  Id: string;
begin
  EndEdit;
  FDocument.BeginEdit;
  try
    for Id in FDocument.Selection do
      if FDocument.Page.Find(Id) <> nil then
        FDocument.SetStyle(Id, WithStyle(FDocument.Page.Find(Id).Style, Key, Value));
  finally
    FDocument.EndEdit;
  end;
end;

procedure TOfficeDiagramView.SetStyles(const Patch: string);
var
  Id: string;
begin
  EndEdit;
  FDocument.BeginEdit;
  try
    for Id in FDocument.Selection do
      if FDocument.Page.Find(Id) <> nil then
        FDocument.SetStyle(Id, MergeStyle(FDocument.Page.Find(Id).Style, Patch));
  finally
    FDocument.EndEdit;
  end;
end;

function TOfficeDiagramView.StyleOf(const Key: string; const Default: string): string;
var
  Id, Value: string;
  IsFirst: Boolean;
begin
  Result := '';
  IsFirst := True;
  for Id in FDocument.Selection do
  begin
    if FDocument.Page.Find(Id) = nil then Continue;
    Value := FDocument.Page.Find(Id).Look.Text(Key, Default);
    if IsFirst then
      Result := Value
    else if Result <> Value then
      Exit('');
    IsFirst := False;
  end;
end;

function TOfficeDiagramView.HasFont(Bit: Integer): Boolean;
var
  Id: string;
begin
  Result := HasSelection;
  for Id in FDocument.Selection do
    if FDocument.Page.Find(Id) <> nil then
      Result := Result and
        (Trunc(FDocument.Page.Find(Id).Look.Number('fontStyle')) and Bit <> 0);
end;

procedure TOfficeDiagramView.ToggleFont(Bit: Integer);
var
  Id: string;
  Value: Integer;
  TakeAway: Boolean;
begin
  EndEdit;
  TakeAway := HasFont(Bit);
  FDocument.BeginEdit;
  try
    for Id in FDocument.Selection do
    begin
      Value := Trunc(FDocument.Page.Find(Id).Look.Number('fontStyle')) or Bit;
      if TakeAway then
        Value := Value and not Bit;
      FDocument.SetStyle(Id, WithStyle(FDocument.Page.Find(Id).Style, 'fontStyle',
        IntToStr(Value)));
    end;
  finally
    FDocument.EndEdit;
  end;
end;

procedure TOfficeDiagramView.Turn(Degrees: Double);
var
  Id, Text: string;
  Cell: TDiagramCell;
  Value: Double;
begin
  EndEdit;
  FDocument.BeginEdit;
  try
    for Id in FDocument.Selection do
    begin
      Cell := FDocument.Page.Find(Id);
      if (Cell = nil) or (Cell.Kind <> ckVertex) or not CanChange(Id, 'rotatable') then Continue;
      Value := Cell.Look.Number('rotation') + Degrees;
      Value := Value - 360 * Int(Value / 360);
      if Value < 0 then
        Value := Value + 360;
      Text := IntToStr(Round(Value));
      if Text = '0' then
        Text := '';
      FDocument.SetStyle(Id, WithStyle(Cell.Style, 'rotation', Text));
    end;
  finally
    FDocument.EndEdit;
  end;
end;

procedure TOfficeDiagramView.Flip(const Key: string);
var
  Id, Value: string;
begin
  EndEdit;
  FDocument.BeginEdit;
  try
    for Id in FDocument.Selection do
    begin
      Value := '1';
      if FDocument.Page.Find(Id).Look.Flag(Key) then
        Value := '';
      FDocument.SetStyle(Id, WithStyle(FDocument.Page.Find(Id).Style, Key, Value));
    end;
  finally
    FDocument.EndEdit;
  end;
end;

procedure TOfficeDiagramView.Fold(const Id: string);
var
  Cell: TDiagramCell;
  Width, Height: Double;
begin
  EndEdit;
  Cell := FDocument.Page.Find(Id);
  if (Cell = nil) or (Cell.Kind <> ckVertex) then Exit;
  Width := 80;
  Height := 30;
  if IsContainer(Cell) then
    if Cell.Look.Flag('horizontal', True) then
    begin
      Width := Cell.Width;
      Height := Max(FoldSize + 2 * FoldInset, Cell.Look.Number('startSize', 40));
    end
    else
    begin
      Width := Max(FoldSize + 2 * FoldInset, Cell.Look.Number('startSize', 40));
      Height := Cell.Height;
    end;
  FDocument.Fold(Id, not Cell.Collapsed, Width, Height);
end;

procedure TOfficeDiagramView.Undo;
begin
  EndEdit;
  FDocument.Undo;
  SelectionChanged;
end;

procedure TOfficeDiagramView.Redo;
begin
  EndEdit;
  FDocument.Redo;
  SelectionChanged;
end;

{ Pages }

procedure TOfficeDiagramView.SetPageIndex(Value: Integer);
begin
  if (Value = FDocument.PageIndex) or (Value < 0) or (Value >= FDocument.PageCount) then Exit;
  EndEdit;
  FDocument.PageIndex := Value;
  FPicture.Build(FDocument.Page);
  FHover := '';
  ZoomToFit;
  SelectionChanged;
end;

procedure TOfficeDiagramView.AddPage(const Name: string);
begin
  EndEdit;
  FDocument.AddPage(Name);
  ZoomToFit;
  SelectionChanged;
end;

procedure TOfficeDiagramView.DuplicatePage(const Name: string);
begin
  EndEdit;
  FDocument.DuplicatePage(Name);
  ZoomToFit;
  SelectionChanged;
end;

procedure TOfficeDiagramView.DeletePage;
begin
  EndEdit;
  FDocument.RemovePage(FDocument.PageIndex);
  ZoomToFit;
  SelectionChanged;
end;

procedure TOfficeDiagramView.RenamePage(const Name: string);
begin
  FDocument.RenamePage(FDocument.PageIndex, Name);
end;

{ Labels }

procedure TOfficeDiagramView.EditLabel;
var
  Cell: TDiagramCell;
begin
  EndEdit;
  Cell := Selected;
  if (Cell = nil) or not CanChange(Cell.Id, 'editable') then Exit;
  MakeVisible(Cell.Id);
  FEditedId := Cell.Id;
  SetFieldText(FMemo, Cell.Text);
  PlaceMemo;
  FMemo.Visible := True;
  if HandleAllocated and FMemo.CanFocus then
    FMemo.SetFocus;
  FMemo.SelectAll;
end;

procedure TOfficeDiagramView.PlaceMemo;
var
  Cell: TCellPicture;
  Box: TDiagramRect;
  Middle: TPoint;
  W, H: Integer;
begin
  if not Editing then Exit;
  Cell := FPicture.Find(FEditedId);
  if Cell = nil then Exit;
  Box := Cell.Place.Bounds;
  if Cell.Place.IsEdge then
    Box := DiagramRect(Cell.Place.LabelX, Cell.Place.LabelY, 0, 0)
  else if Cell.Place.Style.Text('shape') = 'swimlane' then
    Box.Height := Min(Box.Height, 40);
  if Cell.Text <> nil then
    if Cell.Place.IsEdge or not RectHolds(Box, Cell.Text.Box.X + Cell.Text.Box.Width / 2,
      Cell.Text.Box.Y + Cell.Text.Box.Height / 2) then
      Box := Cell.Text.Box;
  Middle := ToView(Box.X + Box.Width / 2, Box.Y + Box.Height / 2);
  { Text that is too small to read is not typed that small. }
  FMemo.Font.Height := -EnsureRange(Round(Cell.Place.Style.Number('fontSize', 12) * FScale), 12, 60);
  W := EnsureRange(Round(Box.Width * FScale), 120, Max(120, ClientWidth - 8));
  H := EnsureRange(Round(Box.Height * FScale), -FMemo.Font.Height * 2 + 10,
    Max(60, ClientHeight - 8));
  FMemo.SetBounds(EnsureRange(Middle.X - W div 2, 4, Max(4, ClientWidth - W - 4)),
    EnsureRange(Middle.Y - H div 2, 4, Max(4, ClientHeight - H - 4)), W, H);
end;

procedure TOfficeDiagramView.EndEdit(Keep: Boolean);
var
  Id, Text: string;
  Cell: TDiagramCell;
begin
  if not Editing or FEndingEdit then Exit;
  FEndingEdit := True;
  try
    Id := FEditedId;
    Text := FMemo.Text;
    FEditedId := '';
    if HandleAllocated and FMemo.Focused and CanFocus then
      SetFocus;
    FMemo.Visible := False;
    if not Keep then Exit;
    Cell := FDocument.Page.Find(Id);
    { A label that stays the same keeps its tags. }
    if (Cell = nil) or (Cell.Text = Text) then Exit;
    FDocument.SetValue(Id, TextToLabel(Text, HasHtmlLabel(Cell.Style)));
  finally
    FEndingEdit := False;
  end;
end;

procedure TOfficeDiagramView.MemoExit(Sender: TObject);
begin
  EndEdit;
end;

procedure TOfficeDiagramView.MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  case Key of
    vkReturn:
      { With Shift the label gets another line. }
      if not (ssShift in Shift) then
      begin
        Key := 0;
        EndEdit;
      end;
    vkEscape:
      begin
        Key := 0;
        EndEdit(False);
      end;
    vkTab:
      begin
        Key := 0;
        EndEdit;
      end;
  end;
end;

{ Places }

function TOfficeDiagramView.ToPageX(X: Double): Double;
begin
  Result := (X - FOffsetX) / FScale;
end;

function TOfficeDiagramView.ToPageY(Y: Double): Double;
begin
  Result := (Y - FOffsetY) / FScale;
end;

function TOfficeDiagramView.ToView(X, Y: Double): TPoint;
begin
  Result := Point(Round(X * FScale + FOffsetX), Round(Y * FScale + FOffsetY));
end;

procedure TOfficeDiagramView.SetScale(Value: Double);
begin
  Zoom(Value / FScale, ClientWidth div 2, ClientHeight div 2);
end;

procedure TOfficeDiagramView.Zoom(Factor: Double; X, Y: Integer);
var
  PageX, PageY: Double;
begin
  PageX := ToPageX(X);
  PageY := ToPageY(Y);
  FScale := EnsureRange(FScale * Factor, SmallestScale, LargestScale);
  FOffsetX := X - PageX * FScale;
  FOffsetY := Y - PageY * FScale;
  FFitting := False;
  PlaceMemo;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TOfficeDiagramView.ZoomToFit;
const
  Edge = 40;
var
  Box: TDiagramRect;
begin
  Box := FPicture.Bounds;
  FScale := EnsureRange(Min(Max(40, ClientWidth - 2 * Edge) / Max(1, Box.Width),
    Max(40, ClientHeight - 2 * Edge) / Max(1, Box.Height)), SmallestScale, 1);
  FOffsetX := Round(ClientWidth / 2 - (Box.X + Box.Width / 2) * FScale);
  FOffsetY := Round(ClientHeight / 2 - (Box.Y + Box.Height / 2) * FScale);
  { An empty page begins at its corner. }
  if FPicture.Count = 0 then
  begin
    FOffsetX := Edge;
    FOffsetY := Edge;
  end;
  { Stays so until the page is moved, because the control often gets its size later }
  FFitting := True;
  PlaceMemo;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TOfficeDiagramView.MakeVisible(const Id: string);
const
  Edge = 24;
var
  Place: TCellPlace;
  Box: TDiagramRect;
  DX, DY: Double;

  function Shift(First, Last, Room: Double): Double;
  begin
    Result := 0;
    if Last > Room - Edge then
      Result := Room - Edge - Last;
    if First + Result < Edge then
      Result := Edge - First;
  end;

begin
  Place := FPicture.Layout.Find(Id);
  if Place = nil then Exit;
  Box := Place.Bounds;
  DX := Shift(Box.X * FScale + FOffsetX, (Box.X + Box.Width) * FScale + FOffsetX, ClientWidth);
  DY := Shift(Box.Y * FScale + FOffsetY, (Box.Y + Box.Height) * FScale + FOffsetY, ClientHeight);
  if (DX = 0) and (DY = 0) then Exit;
  FOffsetX := FOffsetX + DX;
  FOffsetY := FOffsetY + DY;
  FFitting := False;
  PlaceMemo;
  Invalidate;
end;

procedure TOfficeDiagramView.Resize;
begin
  inherited Resize;
  if FFitting then
    ZoomToFit
  else
    PlaceMemo;
end;

{ What can be dragged }

const
  { The handles of a shape: parts of its width and height }
  HandleX: array[0..7] of Double = (0, 0.5, 1, 1, 1, 0.5, 0, 0);
  HandleY: array[0..7] of Double = (0, 0, 0, 0.5, 1, 1, 1, 0.5);
  { The arrows: up, right, down and left }
  ArrowX: array[0..3] of Integer = (0, 1, 0, -1);
  ArrowY: array[0..3] of Integer = (-1, 0, 1, 0);

function TOfficeDiagramView.LineHandles(Place: TCellPlace): TDiagramPoints;
var
  Fixed: TDiagramPoints;
  Origin: TDiagramPoint;
  I: Integer;
begin
  { The ends, and the points that the file has. Without any, the way of the line itself. }
  Origin := DiagramPoint(0, 0);
  if Place.Parent <> nil then
    Origin := DiagramPoint(Place.Parent.OriginX, Place.Parent.OriginY);
  SetLength(Fixed, Length(Place.Cell.Points) + 2);
  Fixed[0] := Place.Points[0];
  for I := 0 to High(Place.Cell.Points) do
    Fixed[I + 1] := DiagramPoint(Place.Cell.Points[I].X + Origin.X,
      Place.Cell.Points[I].Y + Origin.Y);
  Fixed[High(Fixed)] := Place.Points[High(Place.Points)];
  SetLength(Result, 2 * Length(Fixed) - 1);
  for I := 0 to High(Fixed) do
  begin
    Result[2 * I] := Fixed[I];
    if I < High(Fixed) then
      Result[2 * I + 1] := DiagramPoint((Fixed[I].X + Fixed[I + 1].X) / 2,
        (Fixed[I].Y + Fixed[I + 1].Y) / 2);
  end;
  if Place.Cell.Points = nil then
    Result[1] := Place.PointAt(0, 0, 0, 0);
end;

function TOfficeDiagramView.FindHandle(X, Y: Integer): Integer;
var
  Place: TCellPlace;
  Points: TDiagramPoints;
  P: TDiagramPoint;
  I: Integer;

  function IsNear(const At: TDiagramPoint): Boolean;
  begin
    Result := (Abs(At.X * FScale + FOffsetX - X) <= HandleReach) and
      (Abs(At.Y * FScale + FOffsetY - Y) <= HandleReach);
  end;

begin
  Result := -1;
  if Selected = nil then Exit;
  Place := FPicture.Layout.Find(Selected.Id);
  if (Place = nil) or not Place.Placed or (StyleValue(Selected.Style, 'locked') = '1') then Exit;
  if Place.IsEdge then
  begin
    Points := LineHandles(Place);
    { The ends first, as they may lie on others }
    if IsNear(Points[0]) then Exit(0);
    if IsNear(Points[High(Points)]) then Exit(High(Points));
    for I := 1 to High(Points) - 1 do
      if IsNear(Points[I]) then Exit(I);
    Exit;
  end;
  if not CanChange(Selected.Id, 'resizable') then Exit;
  for I := 0 to 7 do
  begin
    P := TurnPoint(Place.Box.X + HandleX[I] * Place.Box.Width,
      Place.Box.Y + HandleY[I] * Place.Box.Height, Place.Rotation, Place.CenterX, Place.CenterY);
    if IsNear(P) then Exit(I);
  end;
end;

function TOfficeDiagramView.FindArrow(X, Y: Integer): Integer;
var
  Place: TCellPlace;
  Box: TDiagramRect;
  I: Integer;
begin
  Place := FPicture.Layout.Find(FHover);
  if (Place <> nil) and not Place.IsEdge then
  begin
    Box := Place.Bounds;
    for I := 0 to 3 do
      if (Abs((Place.CenterX + ArrowX[I] * Box.Width / 2) * FScale + FOffsetX +
        ArrowX[I] * ArrowDistance - X) <= ArrowReach) and
        (Abs((Place.CenterY + ArrowY[I] * Box.Height / 2) * FScale + FOffsetY +
        ArrowY[I] * ArrowDistance - Y) <= ArrowReach) then
        Exit(I);
  end;
  Result := -1;
end;

{ The shape whose sign for folding is at a point }
function TOfficeDiagramView.FindFold(X, Y: Double): string;
var
  I: Integer;
begin
  for I := FPicture.Count - 1 downto 0 do
    with FPicture[I].Place do
      if not IsEdge and IsContainer(Cell) and (StyleValue(Cell.Style, 'collapsible', '1') <> '0') and
        RectHolds(DiagramRect(Box.X + FoldInset, Box.Y + FoldInset, FoldSize, FoldSize), X, Y) and
        (FDocument.Page.ChildrenOf(Cell.Id) <> nil) then
        Exit(Cell.Id);
  Result := '';
end;

function TOfficeDiagramView.ContainerAt(X, Y: Double; const Without: TCellIds): string;
var
  Place: TCellPlace;
  Id: string;
  I: Integer;
  Taken: Boolean;
begin
  for I := FPicture.Count - 1 downto 0 do
  begin
    Place := FPicture[I].Place;
    if Place.IsEdge or not RectHolds(Place.Box, X, Y) or not IsContainer(Place.Cell) or
      Place.Cell.Collapsed or not CanChange(Place.Cell.Id, 'dropTarget') then Continue;
    Taken := False;
    for Id in Without do
      Taken := Taken or (Id = Place.Cell.Id) or IsBelow(Place.Cell.Id, Id);
    if not Taken then
      Exit(Place.Cell.Id);
  end;
  Result := '';
end;

{ Input }

function TOfficeDiagramView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Shift * [ssCtrl, ssMeta, ssAlt] = []) and ((Key = vkReturn) or (Key = vkTab) or
    (Key = vkEscape) and (HasSelection or (FAction <> daNone)));
end;

procedure TOfficeDiagramView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Pressed: Word;
  Step: Double;
begin
  inherited KeyDown(Key, Shift);
  Pressed := Key;
  if (Pressed in [vkDelete, vkBack]) and (Shift * [ssCtrl, ssMeta] <> []) then
  begin
    Key := 0;
    DeleteSelected(True);
    Exit;
  end;
  if (Shift * [ssCtrl, ssMeta] <> []) and (Shift * [ssAlt, ssShift] = []) then
  begin
    { The others are in the menus. These are also for the field of a label, so they cannot be. }
    case Pressed of
      Ord('C'): CopyToClipboard;
      Ord('X'): CutToClipboard;
      Ord('V'): PasteFromClipboard;
      Ord('A'): SelectAll;
    else
      Exit;
    end;
    Key := 0;
    Exit;
  end;
  if Shift * [ssCtrl, ssMeta, ssAlt] <> [] then Exit;
  Key := 0;
  Step := 1;
  if ssShift in Shift then
    Step := GridSize;
  case Pressed of
    vkReturn, vkF2: EditLabel;
    vkTab: SelectNext(ssShift in Shift);
    vkDelete, vkBack: DeleteSelected;
    vkLeft: Nudge(-Step, 0);
    vkRight: Nudge(Step, 0);
    vkUp: Nudge(0, -Step);
    vkDown: Nudge(0, Step);
    vkSpace: FSpaceDown := True;
    vkEscape:
      if FAction <> daNone then
      begin
        FAction := daNone;
        Invalidate;
      end
      else if HasSelection then
        Select([])
      else
        Key := Pressed;
  else
    Key := Pressed;
  end;
end;

procedure TOfficeDiagramView.KeyUp(var Key: Word; Shift: TShiftState);
begin
  inherited KeyUp(Key, Shift);
  if Key = vkSpace then
    FSpaceDown := False;
end;

procedure TOfficeDiagramView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Place: TCellPlace;
  Target: string;
  I: Integer;

  { From the mouse to a part of the line }
  function DistanceTo(Part: Integer): Double;
  begin
    if 2 * Part + 2 > High(FPoints) then Exit(Infinity);
    Result := SegmentDistance(FPoints[2 * Part].X, FPoints[2 * Part].Y, FPoints[2 * Part + 2].X,
      FPoints[2 * Part + 2].Y, ToPageX(X), ToPageY(Y));
  end;

begin
  if ssDouble in Shift then
  begin
    { DblClick came before this, and what it began to edit goes on. }
    inherited MouseDown(Button, Shift, X, Y);
    Exit;
  end;
  EndEdit;
  if CanFocus and not Focused then
    SetFocus;
  FDownX := X;
  FDownY := Y;
  FOldX := X;
  FOldY := Y;
  FMoved := False;
  FPickLater := '';
  FDropLater := '';
  FShift := DiagramPoint(0, 0);
  FAction := daNone;
  if (Button = mbMiddle) or (Button = mbLeft) and FSpaceDown then
  begin
    FAction := daPan;
    inherited MouseDown(Button, Shift, X, Y);
    Exit;
  end;
  if Button = mbLeft then
  begin
    FHandle := FindHandle(X, Y);
    if FHandle >= 0 then
    begin
      FCell := Selected.Id;
      Place := FPicture.Layout.Find(FCell);
      if Place.IsEdge then
      begin
        FPoints := LineHandles(Place);
        FAction := daPoint;
        if (FHandle = 0) or (FHandle = High(FPoints)) then
          FAction := daEnd;
      end
      else
      begin
        FResized := Place.Box;
        FAction := daResize;
      end;
      Exit;
    end;
    FHandle := FindArrow(X, Y);
    if FHandle >= 0 then
    begin
      FCell := FHover;
      FAction := daConnect;
      Exit;
    end;
    Target := FindFold(ToPageX(X), ToPageY(Y));
    if Target <> '' then
    begin
      Fold(Target);
      Exit;
    end;
  end;
  Place := FPicture.CellAt(ToPageX(X), ToPageY(Y), 5 / FScale);
  Target := TargetOf(Place);
  if Target = '' then
  begin
    if Shift * [ssShift, ssCtrl, ssMeta] = [] then
      Select([]);
    if Button = mbLeft then
      FAction := daBand;
  end
  else
  begin
    if (Button = mbLeft) and (Shift * [ssShift, ssCtrl, ssMeta] <> []) then
    begin
      { Adds it to the selection, or takes it out when it is not dragged }
      if HasId(FDocument.Selection, Target) then
        FDropLater := Target
      else
      begin
        AddId(FDocument.Selection, Target);
        SelectionChanged;
      end;
    end
    else if not HasId(FDocument.Selection, Target) then
      Select([Target])
    else if Length(FDocument.Selection) > 1 then
      FPickLater := Target
    else if (Place.Cell.Id <> Target) and not Place.IsEdge then
      FPickLater := Place.Cell.Id;
    if (Button = mbLeft) and CanChange(Target, 'movable') then
    begin
      FCell := Target;
      FAction := daMove;
      if (Selected <> nil) and (Selected.Kind = ckEdge) then
      begin
        Place := FPicture.Layout.Find(Target);
        if (FPicture.Find(Target).Text <> nil) and
          RectHolds(FPicture.Find(Target).Text.Box, ToPageX(X), ToPageY(Y)) then
          FAction := daLabel
        else if (Selected.Source <> '') or (Selected.Target <> '') then
        begin
          { A line that hangs on shapes gets a new point where it is dragged. }
          FPoints := LineHandles(Place);
          FHandle := 1;
          for I := 1 to High(FPoints) div 2 do
            if DistanceTo(I) < DistanceTo(FHandle div 2) then
              FHandle := 2 * I + 1;
          FAction := daPoint;
        end;
      end;
    end;
  end;
  inherited MouseDown(Button, Shift, X, Y);
end;

procedure TOfficeDiagramView.Resizing(X, Y: Double; Free, KeepShape: Boolean);
var
  Place: TCellPlace;
  P, Center: TDiagramPoint;
  Left, Top, Right, Bottom, Factor: Double;
begin
  Place := FPicture.Layout.Find(FCell);
  P := TurnPoint(X, Y, -Place.Rotation, Place.CenterX, Place.CenterY);
  if not Free then
    P := DiagramPoint(Snap(P.X), Snap(P.Y));
  Left := Place.Box.X;
  Top := Place.Box.Y;
  Right := Left + Place.Box.Width;
  Bottom := Top + Place.Box.Height;
  if HandleX[FHandle] = 0 then
    Left := Min(P.X, Right - 1)
  else if HandleX[FHandle] = 1 then
    Right := Max(P.X, Left + 1);
  if HandleY[FHandle] = 0 then
    Top := Min(P.Y, Bottom - 1)
  else if HandleY[FHandle] = 1 then
    Bottom := Max(P.Y, Top + 1);
  if (KeepShape or (Place.Style.Text('aspect') = 'fixed')) and (Place.Box.Width > 0) and
    (Place.Box.Height > 0) then
  begin
    { The side that was dragged further counts at a corner. }
    if HandleX[FHandle] = 0.5 then
      Factor := (Bottom - Top) / Place.Box.Height
    else if HandleY[FHandle] = 0.5 then
      Factor := (Right - Left) / Place.Box.Width
    else
      Factor := Max((Right - Left) / Place.Box.Width, (Bottom - Top) / Place.Box.Height);
    if HandleX[FHandle] = 0 then
      Left := Right - Place.Box.Width * Factor
    else
      Right := Left + Place.Box.Width * Factor;
    if HandleY[FHandle] = 0 then
      Top := Bottom - Place.Box.Height * Factor
    else
      Bottom := Top + Place.Box.Height * Factor;
  end;
  { A shape turns around its middle, and this has moved. The other side is to stay. }
  Center := TurnPoint((Left + Right) / 2, (Top + Bottom) / 2, Place.Rotation, Place.CenterX,
    Place.CenterY);
  FResized := DiagramRect(Center.X - (Right - Left) / 2, Center.Y - (Bottom - Top) / 2,
    Right - Left, Bottom - Top);
end;

procedure TOfficeDiagramView.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  Place: TCellPlace;
  Box: TDiagramRect;
  Id: string;
  Free: Boolean;
  Edge: Double;
begin
  inherited MouseMove(Shift, X, Y);
  { Alt leaves the grid out. }
  Free := ssAlt in Shift;
  if FAction = daNone then
  begin
    { The arrows stay while the mouse goes to them. }
    Id := '';
    Place := FPicture.CellAt(ToPageX(X), ToPageY(Y), 0, True);
    if (Place <> nil) and not Place.IsEdge and Place.Cell.Connectable and
      not Place.Cell.Relative and not (ssLeft in Shift) then
      Id := TargetOf(Place)
    else
    begin
      Place := FPicture.Layout.Find(FHover);
      Edge := (ArrowDistance + ArrowReach) / FScale;
      if Place <> nil then
      begin
        Box := Place.Bounds;
        if RectHolds(DiagramRect(Box.X - Edge, Box.Y - Edge, Box.Width + 2 * Edge,
          Box.Height + 2 * Edge), ToPageX(X), ToPageY(Y)) then
          Id := FHover;
      end;
    end;
    if (Id <> '') and (FPicture.Layout.Find(Id) <> nil) and
      not FPicture.Layout.Find(Id).Cell.Connectable then
      Id := '';
    if Id <> FHover then
    begin
      FHover := Id;
      Invalidate;
    end;
    if FindArrow(X, Y) >= 0 then
      Cursor := crCross
    else if FindHandle(X, Y) >= 0 then
      Cursor := crSizeAll
    else
      Cursor := crDefault;
    Exit;
  end;
  if FAction = daPan then
  begin
    FOffsetX := FOffsetX + X - FOldX;
    FOffsetY := FOffsetY + Y - FOldY;
    FFitting := False;
    FOldX := X;
    FOldY := Y;
    Invalidate;
    Exit;
  end;
  FOldX := X;
  FOldY := Y;
  if not FMoved and (Hypot(X - FDownX, Y - FDownY) < DragDistance) then Exit;
  FMoved := True;
  FFitting := False;
  case FAction of
    daMove, daLabel:
      begin
        FShift := DiagramPoint((X - FDownX) / FScale, (Y - FDownY) / FScale);
        if ssShift in Shift then
          if Abs(FShift.X) > Abs(FShift.Y) then
            FShift.Y := 0
          else
            FShift.X := 0;
        if not Free and (FAction = daMove) and BoxOf(Tops, Box) then
        begin
          if FShift.X <> 0 then
            FShift.X := Snap(Box.X + FShift.X) - Box.X;
          if FShift.Y <> 0 then
            FShift.Y := Snap(Box.Y + FShift.Y) - Box.Y;
        end;
      end;
    daResize: Resizing(ToPageX(X), ToPageY(Y), Free, ssShift in Shift);
  end;
  Invalidate;
end;

procedure TOfficeDiagramView.MouseLeave;
begin
  inherited MouseLeave;
  if (FHover = '') or (FAction <> daNone) then Exit;
  FHover := '';
  Invalidate;
end;

procedure TOfficeDiagramView.FinishBand;
var
  Box: TDiagramRect;
  Ids: TCellIds;
  I: Integer;
  Own: TDiagramRect;
begin
  Box := DiagramRect(Min(ToPageX(FDownX), ToPageX(FOldX)), Min(ToPageY(FDownY), ToPageY(FOldY)),
    Abs(FOldX - FDownX) / FScale, Abs(FOldY - FDownY) / FScale);
  Ids := Copy(FDocument.Selection);
  for I := 0 to FPicture.Count - 1 do
  begin
    Own := FPicture[I].Place.Bounds;
    if (FPicture[I].Place.Parent = nil) and (Own.X >= Box.X) and (Own.Y >= Box.Y) and
      (Own.X + Own.Width <= Box.X + Box.Width) and (Own.Y + Own.Height <= Box.Y + Box.Height) and
      CanChange(FPicture[I].Place.Cell.Id, 'selectable') and
      not HasId(Ids, FPicture[I].Place.Cell.Id) then
      AddId(Ids, FPicture[I].Place.Cell.Id);
  end;
  FDocument.Selection := Ids;
  SelectionChanged;
end;

procedure TOfficeDiagramView.FinishMove(FreeMove: Boolean);
var
  Ids, Lines: TCellIds;
  Id, Target, Parent: string;
  Cell: TDiagramCell;
  Old, New: TCellPlace;
  From, Into: TDiagramPoint;
  I: Integer;

  { Whether an end of a line goes with what is moved }
  function Goes(const AId: string): Boolean;
  var
    Other: string;
  begin
    for Other in Ids do
      if (Other = AId) or IsBelow(AId, Other) then Exit(True);
    Result := False;
  end;

begin
  Ids := Tops;
  { Lines whose both ends are moved take their points along. }
  Lines := nil;
  for I := 0 to FDocument.Page.Count - 1 do
  begin
    Cell := FDocument.Page[I];
    if (Cell.Kind = ckEdge) and (Cell.Points <> nil) and (Cell.Source <> '') and
      (Cell.Target <> '') and not Goes(Cell.Id) and Goes(Cell.Source) and Goes(Cell.Target) then
      AddId(Lines, Cell.Id);
  end;
  Target := ContainerAt(ToPageX(FOldX), ToPageY(FOldY), Ids);
  New := FPicture.Layout.Find(Target);
  FDocument.BeginEdit;
  try
    for Id in Ids do
    begin
      if not CanChange(Id, 'movable') then Continue;
      Cell := FDocument.Page.Find(Id);
      Old := FPicture.Layout.Find(Id).Parent;
      Parent := Cell.Parent;
      { Into the container below the mouse, or out of the one it was in }
      if not FreeMove and (Cell.Kind = ckVertex) and not Cell.Relative then
        if New <> nil then
          Parent := Target
        else if (Old <> nil) and IsContainer(Old.Cell) then
          Parent := FDocument.NeedLayer;
      From := DiagramPoint(0, 0);
      Into := From;
      if Parent <> Cell.Parent then
      begin
        if Old <> nil then
          From := DiagramPoint(Old.OriginX, Old.OriginY);
        if Parent = Target then
          Into := DiagramPoint(New.OriginX, New.OriginY);
        FDocument.SetParent(Id, Parent);
      end;
      MoveCell(Id, FShift.X + From.X - Into.X, FShift.Y + From.Y - Into.Y);
    end;
    for Id in Lines do
      MoveCell(Id, FShift.X, FShift.Y);
  finally
    FDocument.EndEdit;
  end;
  SelectionChanged;
end;

procedure TOfficeDiagramView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Done: TDiagramAction;
  Place, Other: TCellPlace;
  Origin, P: TDiagramPoint;
  Points: TDiagramPoints;
  Id, Target: string;
  Ids: TCellIds;
  Cell: TDiagramCell;
  I, N: Integer;
begin
  Done := FAction;
  FAction := daNone;
  FOldX := X;
  FOldY := Y;
  Invalidate;
  if not FMoved then
  begin
    { A click, and no dragging }
    if (Done = daConnect) and (Button = mbLeft) then
    begin
      Place := FPicture.Layout.Find(FCell);
      AddFrom(FCell, Place.CenterX + ArrowX[FHandle] * (Place.Bounds.Width + 60),
        Place.CenterY + ArrowY[FHandle] * (Place.Bounds.Height + 60), '');
      MakeVisible(FDocument.Selection[0]);
    end
    else if (FPickLater <> '') and (Button = mbLeft) then
      Select([FPickLater])
    else if (FDropLater <> '') and (Button = mbLeft) then
    begin
      Ids := nil;
      for Id in FDocument.Selection do
        if Id <> FDropLater then
          AddId(Ids, Id);
      FDocument.Selection := Ids;
      SelectionChanged;
    end;
    inherited MouseUp(Button, Shift, X, Y);
    Exit;
  end;
  if Done in [daEnd, daConnect] then
  begin
    { Where the line ends: at a shape, or in the open }
    Other := FPicture.CellAt(ToPageX(X), ToPageY(Y), 0, True);
    Target := '';
    if (Other <> nil) and not Other.IsEdge and Other.Cell.Connectable then
      Target := Other.Cell.Id;
  end;
  case Done of
    daBand: FinishBand;
    daMove: FinishMove(ssAlt in Shift);
    daLabel:
      begin
        Cell := FDocument.Page.Find(FCell);
        FDocument.SetOffset(FCell, Cell.OffsetX + FShift.X, Cell.OffsetY + FShift.Y);
      end;
    daResize:
      begin
        Place := FPicture.Layout.Find(FCell);
        FDocument.SetBox(FCell, Place.Cell.X + FResized.X - Place.Box.X,
          Place.Cell.Y + FResized.Y - Place.Box.Y, FResized.Width, FResized.Height);
      end;
    daConnect:
      if Target <> FCell then
        AddFrom(FCell, ToPageX(X), ToPageY(Y), Target);
    daEnd, daPoint:
      begin
        Place := FPicture.Layout.Find(FCell);
        Origin := DiagramPoint(0, 0);
        if Place.Parent <> nil then
          Origin := DiagramPoint(Place.Parent.OriginX, Place.Parent.OriginY);
        P := DiagramPoint(ToPageX(X), ToPageY(Y));
        if not (ssAlt in Shift) then
          P := DiagramPoint(Snap(P.X), Snap(P.Y));
        P := DiagramPoint(P.X - Origin.X, P.Y - Origin.Y);
        if Done = daEnd then
        begin
          if Target <> '' then
            FDocument.Connect(FCell, FHandle = 0, Target)
          else
            FDocument.SetEnd(FCell, FHandle = 0, P.X, P.Y);
        end
        else
        begin
          Points := Copy(Place.Cell.Points);
          I := FHandle div 2;
          if Odd(FHandle) then
          begin
            { Between two others comes a new one. }
            SetLength(Points, Length(Points) + 1);
            for N := High(Points) downto I + 1 do
              Points[N] := Points[N - 1];
          end
          else
            Dec(I);
          Points[I] := P;
          FDocument.SetPoints(FCell, Points);
        end;
      end;
  end;
  inherited MouseUp(Button, Shift, X, Y);
end;

procedure TOfficeDiagramView.DblClick;
var
  Place: TCellPlace;
begin
  inherited DblClick;
  FAction := daNone;
  Place := FPicture.CellAt(ToPageX(FDownX), ToPageY(FDownY), 5 / FScale);
  if Place = nil then
    AddShape(TextStyle, '', 100, 30, ToPageX(FDownX), ToPageY(FDownY))
  else if CanChange(Place.Cell.Id, 'selectable') then
    Select([Place.Cell.Id])
  else
    Exit;
  EditLabel;
end;

function TOfficeDiagramView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
  MousePos: TPoint): Boolean;
begin
  if Shift * [ssCtrl, ssMeta] <> [] then
    Zoom(Exp(WheelDelta / 1200), MousePos.X, MousePos.Y)
  else
  begin
    if ssShift in Shift then
      FOffsetX := FOffsetX + WheelDelta / 12
    else
      FOffsetY := FOffsetY + WheelDelta / 12;
    FFitting := False;
    PlaceMemo;
    Invalidate;
  end;
  Result := True;
end;

procedure TOfficeDiagramView.DoEnter;
begin
  inherited DoEnter;
  Invalidate;
end;

procedure TOfficeDiagramView.DoExit;
begin
  inherited DoExit;
  FSpaceDown := False;
  Invalidate;
end;

{ Drawing }

procedure TOfficeDiagramView.DrawGrid(Canvas: TVectorCanvas);
var
  Path: TVectorPath;
  Step, At: Double;
  Pass: Integer;
begin
  Step := GridSize * FScale;
  while Step < 6 do
    Step := Step * 4;
  Path := TVectorPath.Create;
  try
    Canvas.StrokeWidth := 1;
    Canvas.PixelAligned := True;
    for Pass := 0 to 1 do
    begin
      { Every fourth line is stronger. }
      if Pass = 1 then
        Step := Step * 4;
      Path.Clear;
      At := FOffsetX - Step * Int(FOffsetX / Step);
      if At < 0 then
        At := At + Step;
      while At < ClientWidth do
      begin
        Path.MoveTo(At, 0);
        Path.LineTo(At, ClientHeight);
        At := At + Step;
      end;
      At := FOffsetY - Step * Int(FOffsetY / Step);
      if At < 0 then
        At := At + Step;
      while At < ClientHeight do
      begin
        Path.MoveTo(0, At);
        Path.LineTo(ClientWidth, At);
        At := At + Step;
      end;
      Canvas.FillColor := clNone;
      Canvas.StrokeColor := GridColor;
      if Pass = 1 then
        Canvas.StrokeColor := StrongGridColor;
      if Path.Count > 0 then
        Canvas.DrawPath(Path);
    end;
    Canvas.PixelAligned := False;
  finally
    Path.Free;
  end;
end;

{ A box that is turned around its middle }
procedure TOfficeDiagramView.Frame(Canvas: TVectorCanvas; const Box: TDiagramRect; Turn: Double);
var
  Path: TVectorPath;
  P: TDiagramPoint;
  I: Integer;
begin
  Path := TVectorPath.Create;
  try
    for I := 0 to 3 do
    begin
      P := TurnPoint(Box.X + HandleX[2 * I] * Box.Width, Box.Y + HandleY[2 * I] * Box.Height, Turn,
        Box.X + Box.Width / 2, Box.Y + Box.Height / 2);
      if I = 0 then
        Path.MoveTo(P.X, P.Y)
      else
        Path.LineTo(P.X, P.Y);
    end;
    Path.Close;
    Canvas.FillColor := clNone;
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure TOfficeDiagramView.Knob(Canvas: TVectorCanvas; X, Y: Double; Round: Boolean; Fill: TColor);
var
  Path: TVectorPath;
  Half: Double;
begin
  Half := HandleSize / FScale;
  Path := TVectorPath.Create;
  try
    if Round then
      Path.Ellipse(X - Half, Y - Half, 2 * Half, 2 * Half)
    else
      Path.Rectangle(X - Half, Y - Half, 2 * Half, 2 * Half);
    Canvas.FillColor := Fill;
    Canvas.StrokeColor := AccentColor;
    Canvas.StrokeWidth := 1.2 / FScale;
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure TOfficeDiagramView.DrawSelection(Canvas: TVectorCanvas);
var
  Id: string;
  Place: TCellPlace;
  Points: TDiagramPoints;
  Path: TVectorPath;
  P: TDiagramPoint;
  Box: TDiagramRect;
  I: Integer;
  X, Y: Double;
begin
  { The signs for folding }
  Path := TVectorPath.Create;
  try
    for I := 0 to FPicture.Count - 1 do
    begin
      Place := FPicture[I].Place;
      X := Place.Box.X + FoldInset;
      Y := Place.Box.Y + FoldInset;
      if Place.IsEdge or (FindFold(X + 1, Y + 1) <> Place.Cell.Id) then Continue;
      Path.Clear;
      Path.Rectangle(X, Y, FoldSize, FoldSize);
      Path.MoveTo(X + 2, Y + FoldSize / 2);
      Path.LineTo(X + FoldSize - 2, Y + FoldSize / 2);
      if Place.Cell.Collapsed then
      begin
        Path.MoveTo(X + FoldSize / 2, Y + 2);
        Path.LineTo(X + FoldSize / 2, Y + FoldSize - 2);
      end;
      Canvas.FillColor := clWhite;
      Canvas.StrokeColor := clGray;
      Canvas.StrokeWidth := 0.8;
      Canvas.DrawPath(Path);
    end;
    for Id in FDocument.Selection do
    begin
      Place := FPicture.Layout.Find(Id);
      if (Place = nil) or not Place.Placed then Continue;
      Canvas.StrokeColor := AccentColor;
      Canvas.StrokeWidth := 1.2 / FScale;
      { Weaker while the keyboard is elsewhere }
      if not Focused then
        Canvas.StrokeColor := MixColor(AccentColor, clWhite, 0.4);
      Canvas.SetDash([4 / FScale, 3 / FScale]);
      if Place.IsEdge then
      begin
        Path.Clear;
        for I := 0 to High(Place.Points) do
          if I = 0 then
            Path.MoveTo(Place.Points[I].X, Place.Points[I].Y)
          else
            Path.LineTo(Place.Points[I].X, Place.Points[I].Y);
        Canvas.FillColor := clNone;
        Canvas.DrawPath(Path);
      end
      else
        Frame(Canvas, Place.Box, Place.Rotation);
      Canvas.SetDash([]);
    end;
    if (Selected <> nil) and (FAction = daNone) then
    begin
      Place := FPicture.Layout.Find(Selected.Id);
      if (Place <> nil) and Place.Placed and (StyleValue(Selected.Style, 'locked') <> '1') then
        if Place.IsEdge then
        begin
          Points := LineHandles(Place);
          for I := 0 to High(Points) do
            if (I = 0) or (I = High(Points)) then
              Knob(Canvas, Points[I].X, Points[I].Y, True, AccentColor)
            else if Odd(I) then
              Knob(Canvas, Points[I].X, Points[I].Y, True, MixColor(AccentColor, clWhite, 0.75))
            else
              Knob(Canvas, Points[I].X, Points[I].Y, True, clWhite);
        end
        else if CanChange(Selected.Id, 'resizable') then
          for I := 0 to 7 do
          begin
            P := TurnPoint(Place.Box.X + HandleX[I] * Place.Box.Width,
              Place.Box.Y + HandleY[I] * Place.Box.Height, Place.Rotation, Place.CenterX,
              Place.CenterY);
            Knob(Canvas, P.X, P.Y, True, clWhite);
          end;
    end;
    { The arrows for connecting }
    Place := FPicture.Layout.Find(FHover);
    if (Place <> nil) and not Place.IsEdge and (FAction = daNone) and not Editing then
    begin
      Box := Place.Bounds;
      for I := 0 to 3 do
      begin
        X := Place.CenterX + ArrowX[I] * (Box.Width / 2 + ArrowDistance / FScale);
        Y := Place.CenterY + ArrowY[I] * (Box.Height / 2 + ArrowDistance / FScale);
        Path.Clear;
        { A triangle that points away from the shape }
        Path.MoveTo(X + ArrowX[I] * 6 / FScale, Y + ArrowY[I] * 6 / FScale);
        Path.LineTo(X - (ArrowX[I] * 4 - ArrowY[I] * 6) / FScale,
          Y - (ArrowY[I] * 4 + ArrowX[I] * 6) / FScale);
        Path.LineTo(X - (ArrowX[I] * 4 + ArrowY[I] * 6) / FScale,
          Y - (ArrowY[I] * 4 - ArrowX[I] * 6) / FScale);
        Path.Close;
        Canvas.StrokeColor := clNone;
        Canvas.FillColor := MixColor(AccentColor, clWhite, 0.45);
        Canvas.DrawPath(Path);
      end;
    end;
  finally
    Path.Free;
  end;
end;

procedure TOfficeDiagramView.DrawPreview(Canvas: TVectorCanvas);
var
  Path: TVectorPath;
  Id: string;
  Place: TCellPlace;
  Box: TDiagramRect;
  X, Y: Double;
  I: Integer;
begin
  if (FAction in [daNone, daPan]) or not FMoved then Exit;
  X := ToPageX(FOldX);
  Y := ToPageY(FOldY);
  Canvas.StrokeColor := AccentColor;
  Canvas.StrokeWidth := 1.2 / FScale;
  Canvas.FillColor := clNone;
  Path := TVectorPath.Create;
  try
    case FAction of
      daBand:
        begin
          Canvas.SetDash([3 / FScale, 3 / FScale]);
          Path.Rectangle(Min(X, ToPageX(FDownX)), Min(Y, ToPageY(FDownY)),
            Abs(X - ToPageX(FDownX)), Abs(Y - ToPageY(FDownY)));
          Canvas.DrawPath(Path);
        end;
      daMove:
        begin
          for Id in Tops do
          begin
            Place := FPicture.Layout.Find(Id);
            if (Place = nil) or not Place.Placed then Continue;
            Box := Place.Box;
            if Place.IsEdge then
              Box := Place.Bounds;
            Box.X := Box.X + FShift.X;
            Box.Y := Box.Y + FShift.Y;
            Frame(Canvas, Box, Place.Rotation);
          end;
          { The container that they would go into }
          Place := FPicture.Layout.Find(ContainerAt(X, Y, Tops));
          if Place <> nil then
          begin
            Canvas.StrokeWidth := 3 / FScale;
            Canvas.StrokeColor := MixColor(AccentColor, clWhite, 0.4);
            Frame(Canvas, Place.Box, Place.Rotation);
          end;
        end;
      daLabel:
        begin
          Box := FPicture.Find(FCell).Text.Box;
          Box.X := Box.X + FShift.X;
          Box.Y := Box.Y + FShift.Y;
          Frame(Canvas, Box, 0);
        end;
      daResize:
        begin
          Place := FPicture.Layout.Find(FCell);
          Frame(Canvas, FResized, Place.Rotation);
        end;
      daConnect:
        begin
          Place := FPicture.Layout.Find(FCell);
          Path.MoveTo(Place.CenterX + ArrowX[FHandle] * Place.Bounds.Width / 2,
            Place.CenterY + ArrowY[FHandle] * Place.Bounds.Height / 2);
          Path.LineTo(X, Y);
          Canvas.DrawPath(Path);
        end;
      daEnd, daPoint:
        begin
          for I := 0 to High(FPoints) do
          begin
            if Odd(I) and (I <> FHandle) then Continue;
            if I = FHandle then
              if Path.Count = 0 then
                Path.MoveTo(X, Y)
              else
                Path.LineTo(X, Y)
            else if Path.Count = 0 then
              Path.MoveTo(FPoints[I].X, FPoints[I].Y)
            else
              Path.LineTo(FPoints[I].X, FPoints[I].Y);
          end;
          Canvas.DrawPath(Path);
        end;
    end;
    { The shape that a line would end at }
    if FAction in [daEnd, daConnect] then
    begin
      Place := FPicture.CellAt(X, Y, 0, True);
      if (Place <> nil) and not Place.IsEdge and Place.Cell.Connectable then
      begin
        Canvas.StrokeWidth := 3 / FScale;
        Canvas.StrokeColor := MixColor(AccentColor, clWhite, 0.4);
        Frame(Canvas, Place.Box, Place.Rotation);
      end;
    end;
    Canvas.SetDash([]);
  finally
    Path.Free;
  end;
end;

procedure TOfficeDiagramView.Draw(Canvas: TVectorCanvas);
begin
  DrawBox(Canvas, 0, 0, ClientWidth, ClientHeight, 0, FPicture.Ground);
  if FShowsGrid then
    DrawGrid(Canvas);
  Canvas.Scale := FScale;
  Canvas.OffsetX := FOffsetX;
  Canvas.OffsetY := FOffsetY;
  FPicture.Draw(Canvas, DiagramRect(ToPageX(0), ToPageY(0), ClientWidth / FScale,
    ClientHeight / FScale));
  DrawSelection(Canvas);
  DrawPreview(Canvas);
  Canvas.Scale := 1;
  Canvas.OffsetX := 0;
  Canvas.OffsetY := 0;
  if FOutsideColor <> clNone then
    DrawCorners(Canvas, 0, 0, ClientWidth, ClientHeight, 10, FOutsideColor, UiBorder);
end;

procedure TOfficeDiagramView.Paint;
var
  Drawing: TVectorCanvas;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Draw(Drawing);
  finally
    Drawing.Free;
  end;
end;

end.
