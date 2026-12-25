{ A mind map that can be edited, for files in the XMind format.

  Tab adds a topic below the selected one and Return adds one after it. Space or F2 edits
  the title, Delete deletes the branch and the arrow keys go to the next topic. A topic
  that is dragged moves with its branch. Dragging the ground moves the map, and the wheel
  with Command changes the scale. }
unit Office.MindMapView;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.Menus,
  Vcl.VectorGraphics, Office.Json, Office.Xmind.Types, Office.Xmind.Document,
  Office.Xmind.Edit, Office.Xmind.Picture;

type
  EMindMapFile = class(Exception)
  private
    FStatus: TXmindStatus;
  public
    constructor Create(AStatus: TXmindStatus; const Detail: string);
    { Why the file was not opened }
    property Status: TXmindStatus read FStatus;
  end;

  TMapDropPlace = (dpNone, dpInside, dpBefore, dpAfter);

  { A link that was clicked with Command }
  TMapLinkEvent = procedure(Sender: TObject; const Link: string) of object;

  TMindMapView = class(TCustomControl)
  private
    FConnectingFrom: string;
    FDocument: TXmindDocument;
    FDownX, FDownY: Integer;
    FDragging, FPanning, FPressed: Boolean;
    FDropPlace: TMapDropPlace;
    FDropTarget: TMapNode;
    FEditedId: string;
    FEditedLine: Boolean;
    FEditor: TMapEditor;
    FEndingEdit: Boolean;
    FFitting: Boolean;
    FMemo: TMemo;
    FModified: Boolean;
    FNewTopicText: string;
    FOffsetX, FOffsetY: Double;
    FOldX, FOldY: Integer;
    FOutsideColor: TColor;
    FPicture: TMapPicture;
    FScale: Double;
    FSelectedId, FSelectedLine: string;
    FOnChange, FOnSelect, FOnReject: TNotifyEvent;
    FOnLink: TMapLinkEvent;
    FOnZoom: TNotifyEvent;
    function GetCanRedo: Boolean;
    function GetCanUndo: Boolean;
    function GetConnecting: Boolean;
    function GetEditing: Boolean;
    function GetSelected: TMapNode;
    function GetSheetIndex: Integer;
    procedure SetScale(Value: Double);
    procedure SetSelectedId(const Value: string);
    procedure SetSheetIndex(Value: Integer);
    procedure Adopt(ADocument: TXmindDocument);
    procedure DrawDropPlace(Canvas: TVectorCanvas);
    procedure DrawFrame(Canvas: TVectorCanvas; Node: TMapNode; Distance, Width: Double);
    procedure EditorChanged(Sender: TObject);
    procedure FindDropPlace(X, Y: Double);
    procedure DropBranch;
    procedure MemoExit(Sender: TObject);
    procedure MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure PlaceMemo;
    procedure Rebuild;
    procedure SelectNear(DX, DY: Integer);
    procedure StartEdit(const Id, Text: string; Line: Boolean);
    function ToMapX(X: Double): Double;
    function ToMapY(Y: Double): Double;
    { Tells the program when an edit was not possible }
    function Done(Success: Boolean): Boolean;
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
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;

    { Files. A file that cannot be opened raises EMindMapFile and leaves the map as it is. }
    procedure NewMap(const SheetTitle, RootTitle: string);
    procedure LoadFromFile(const FileName: string);
    procedure LoadFromBytes(const Data: TBytes);
    procedure LoadFromOutline(const Text, Untitled: string);
    { Writes to a file next to it first, so that the old one stays when this fails }
    procedure SaveToFile(const FileName: string);
    function ToOutline: string;
    function ToSvg(const FallbackFonts: string = ''): string;

    { Commands for the selected topic. They return False when they were not possible. }
    function AddChild: Boolean;
    function AddSibling(After: Boolean = True): Boolean;
    function AddSummary(const Title: string): Boolean;
    function AddBoundary(const Title: string): Boolean;
    { Deletes the topic with its branch, or the selected line between topics }
    function DeleteSelected: Boolean;
    { Deletes the boundaries around the topic }
    function DeleteBoundaries: Boolean;
    function HasBoundary: Boolean;
    function SetTopicStyle(const Name, Value: string): Boolean;
    { The next topic that is clicked gets a line from the selected one. }
    procedure Connect;
    procedure EditTitle;
    { Takes the title that is being typed }
    procedure EndEdit(Keep: Boolean = True);
    function ToggleFold: Boolean;
    { Folds or opens all topics }
    function FoldAll(Value: Boolean): Boolean;
    procedure Undo;
    procedure Redo;

    procedure AddSheet(const SheetTitle, RootTitle: string);
    procedure DeleteSheet;
    procedure RenameSheet(const Title: string);

    procedure MakeVisible(Node: TMapNode);
    procedure Zoom(Factor: Double; X, Y: Integer);
    procedure ZoomToFit;

    property CanRedo: Boolean read GetCanRedo;
    property CanUndo: Boolean read GetCanUndo;
    { Whether Connect waits for a click }
    property Connecting: Boolean read GetConnecting;
    property Document: TXmindDocument read FDocument;
    property Editing: Boolean read GetEditing;
    { Edits through this one are seen in the map, and can be undone. }
    property Editor: TMapEditor read FEditor;
    property Modified: Boolean read FModified write FModified;
    property Picture: TMapPicture read FPicture;
    { 1 is the real size }
    property Scale: Double read FScale write SetScale;
    { The selected topic, or nil }
    property Selected: TMapNode read GetSelected;
    property SelectedId: string read FSelectedId write SetSelectedId;
    property SheetIndex: Integer read GetSheetIndex write SetSheetIndex;
  published
    property Align;
    property Anchors;
    property Enabled;
    property Font;
    { The title of topics that are added }
    property NewTopicText: string read FNewTopicText write FNewTopicText;
    { Gives the map round corners and a thin frame. This is the color around them. }
    property OutsideColor: TColor read FOutsideColor write FOutsideColor default clNone;
    property ParentShowHint;
    property PopupMenu;
    property ShowHint;
    property TabOrder;
    property TabStop default True;
    property Visible;
    { The map has changed }
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property OnClick;
    property OnDblClick;
    property OnEnter;
    property OnExit;
    property OnKeyDown;
    property OnKeyPress;
    property OnKeyUp;
    property OnLink: TMapLinkEvent read FOnLink write FOnLink;
    property OnMouseDown;
    property OnMouseMove;
    property OnMouseUp;
    { An edit was not made. Editor.Problem says why. }
    property OnReject: TNotifyEvent read FOnReject write FOnReject;
    property OnResize;
    { Scale has changed }
    property OnZoom: TNotifyEvent read FOnZoom write FOnZoom;
    { Another topic is selected, or none }
    property OnSelect: TNotifyEvent read FOnSelect write FOnSelect;
  end;

implementation

uses
  Math, System.UITypes, Office.Ui, Office.Xmind.Outline, Office.FieldUndo;

const
  SmallestScale = 0.1;
  LargestScale = 4;
  { The one accent color of the product: #4338CA, and a lighter one on dark grounds }
  AccentColor = TColor($CA3843);
  LightAccentColor = TColor($F88C81);
  { How far the mouse moves before it drags }
  DragDistance = 5;

{ EMindMapFile }

constructor EMindMapFile.Create(AStatus: TXmindStatus; const Detail: string);
begin
  inherited Create(Detail);
  FStatus := AStatus;
end;

{ TMindMapView }

constructor TMindMapView.Create(AOwner: TComponent);
begin
  FScale := 1;
  FPicture := TMapPicture.Create;
  FNewTopicText := 'New topic';
  FOutsideColor := clNone;
  inherited Create(AOwner);
  ControlStyle := [csCaptureMouse, csClickEvents, csDoubleClicks];
  TabStop := True;
  FMemo := TMemo.Create(Self);
  FMemo.Visible := False;
  FMemo.ParentFont := False;
  FMemo.TabStop := False;
  { Return and Tab end the edit, so they have to come here. }
  FMemo.WantReturns := True;
  FMemo.WantTabs := True;
  FMemo.OnExit := MemoExit;
  FMemo.OnKeyDown := MemoKeyDown;
  InsertInternal(FMemo);
  SetBounds(0, 0, 480, 320);
  NewMap('Map 1', 'Central topic');
end;

destructor TMindMapView.Destroy;
begin
  { The memo tells that it is left when it goes. }
  if FMemo <> nil then
    FMemo.OnExit := nil;
  inherited Destroy;
  FPicture.Free;
  FEditor.Free;
  FDocument.Free;
end;

{ Files }

procedure TMindMapView.Adopt(ADocument: TXmindDocument);
begin
  EndEdit(False);
  FreeAndNil(FEditor);
  { The picture knows topics of the old document. }
  FPicture.Build(ADocument, 0);
  FDocument.Free;
  FDocument := ADocument;
  FEditor := TMapEditor.Create(FDocument);
  FEditor.OnChange := EditorChanged;
  FConnectingFrom := '';
  FSelectedLine := '';
  FSelectedId := FPicture.Root.Id;
  FDropTarget := nil;
  FModified := False;
  ZoomToFit;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

procedure TMindMapView.NewMap(const SheetTitle, RootTitle: string);
begin
  Adopt(TXmindDocument.CreateNew(SheetTitle, RootTitle));
end;

procedure TMindMapView.LoadFromBytes(const Data: TBytes);
var
  NewDocument: TXmindDocument;
  Status: TXmindStatus;
  Detail: string;
begin
  Status := TXmindDocument.Open(Data, NewDocument, Detail);
  if NewDocument = nil then
    raise EMindMapFile.Create(Status, Detail);
  Adopt(NewDocument);
end;

procedure TMindMapView.LoadFromFile(const FileName: string);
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

procedure TMindMapView.LoadFromOutline(const Text, Untitled: string);
begin
  Adopt(TXmindDocument.CreateWith(OutlineToSheets(Text, Untitled)));
end;

procedure TMindMapView.SaveToFile(const FileName: string);
var
  Data: TBytes;
  Stream: TFileStream;
  Partial: string;
begin
  EndEdit;
  Data := FDocument.Save;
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
  FModified := False;
end;

function TMindMapView.ToOutline: string;
var
  I: Integer;
begin
  EndEdit;
  Result := '';
  for I := 0 to FDocument.SheetCount - 1 do
  begin
    if I > 0 then
      Result := Result + #10;
    Result := Result + SheetToOutline(FDocument[I], PlainOutline);
  end;
end;

function TMindMapView.ToSvg(const FallbackFonts: string): string;
begin
  Result := FPicture.ToSvg(FallbackFonts);
end;

{ The state }

function TMindMapView.GetCanRedo: Boolean;
begin
  Result := FEditor.CanRedo;
end;

function TMindMapView.GetCanUndo: Boolean;
begin
  Result := FEditor.CanUndo;
end;

function TMindMapView.GetConnecting: Boolean;
begin
  Result := FConnectingFrom <> '';
end;

function TMindMapView.GetEditing: Boolean;
begin
  Result := FEditedId <> '';
end;

function TMindMapView.GetSelected: TMapNode;
begin
  Result := FPicture.FindNode(FSelectedId);
end;

function TMindMapView.GetSheetIndex: Integer;
begin
  Result := FEditor.SheetIndex;
end;

procedure TMindMapView.SetSheetIndex(Value: Integer);
begin
  if (Value = FEditor.SheetIndex) or (Value < 0) or (Value >= FDocument.SheetCount) then Exit;
  EndEdit;
  FConnectingFrom := '';
  FSelectedLine := '';
  FEditor.SheetIndex := Value;
  Rebuild;
  FSelectedId := FPicture.Root.Id;
  ZoomToFit;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

procedure TMindMapView.SetSelectedId(const Value: string);
begin
  if (FSelectedId = Value) and (FSelectedLine = '') then Exit;
  FSelectedId := Value;
  FSelectedLine := '';
  Invalidate;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

procedure TMindMapView.Rebuild;
begin
  FDropTarget := nil;
  FDropPlace := dpNone;
  FPicture.Build(FDocument, FEditor.SheetIndex);
  Invalidate;
end;

procedure TMindMapView.EditorChanged(Sender: TObject);
var
  Parent: TJson;
  Index: Integer;
begin
  Rebuild;
  FModified := True;
  { The selected topic can be gone, or in a branch that is folded now. }
  while (FSelectedId <> '') and (Selected = nil) do
  begin
    if FEditor.FindTopic(FSelectedId, Parent, Index) = nil then
      Parent := nil;
    if Parent = nil then
      FSelectedId := FPicture.Root.Id
    else
      FSelectedId := TopicId(Parent);
  end;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

function TMindMapView.Done(Success: Boolean): Boolean;
begin
  Result := Success;
  if not Success and (FEditor.Problem <> '') and Assigned(FOnReject) then
    FOnReject(Self);
end;

{ Commands }

function TMindMapView.AddChild: Boolean;
var
  Id: string;
begin
  EndEdit;
  if Selected = nil then Exit(False);
  if Selected.Folded then
    FEditor.SetFolded(FSelectedId, False);
  Id := FEditor.AddChild(FSelectedId, FNewTopicText);
  Result := Done(Id <> '');
  if not Result then Exit;
  SelectedId := Id;
  EditTitle;
end;

function TMindMapView.AddSibling(After: Boolean): Boolean;
var
  Id: string;
begin
  EndEdit;
  if Selected = nil then Exit(False);
  { The central topic has none beside it. }
  if Selected.Parent = nil then Exit(AddChild);
  if Selected.Kind = nkSummary then Exit(False);
  Id := FEditor.AddSibling(FSelectedId, FNewTopicText, After);
  Result := Done(Id <> '');
  if not Result then Exit;
  SelectedId := Id;
  EditTitle;
end;

function TMindMapView.AddSummary(const Title: string): Boolean;
var
  Node: TMapNode;
begin
  EndEdit;
  Node := Selected;
  if (Node = nil) or (Node.Parent = nil) or (Node.Kind = nkSummary) then Exit(False);
  Result := Done(FEditor.AddSummary(Node.Parent.Id, Node.Index, Node.Index, Title) <> '');
end;

function TMindMapView.AddBoundary(const Title: string): Boolean;
var
  Node: TMapNode;
begin
  EndEdit;
  Node := Selected;
  if (Node = nil) or (Node.Parent = nil) or (Node.Kind = nkSummary) then Exit(False);
  Result := Done(FEditor.AddBoundary(Node.Parent.Id, Node.Index, Node.Index, Title) <> '');
end;

{ Whether a boundary goes around the topic }
function Surrounds(Boundary: TJson; Node: TMapNode): Boolean;
var
  Range: TJson;
begin
  Range := Boundary.Find('range');
  if IsText(Range) then Exit(Boundary.Find('topicId').AsString = Node.Id);
  Result := (Node.Parent <> nil) and (Node.Kind <> nkSummary) and
    (Boundary.Find('topicId').AsString = Node.Parent.Id) and
    (Range.Find('start').AsNumber <= Node.Index) and
    (Range.Find('end').AsNumber >= Node.Index);
end;

function TMindMapView.HasBoundary: Boolean;
var
  List: TJson;
  I: Integer;
begin
  Result := False;
  if Selected = nil then Exit;
  List := FPicture.View.Find('boundaries');
  for I := 0 to List.Count - 1 do
    if Surrounds(List[I], Selected) then Exit(True);
end;

function TMindMapView.DeleteBoundaries: Boolean;
var
  Ids: TStringList;
  List: TJson;
  I: Integer;
begin
  EndEdit;
  Result := False;
  if Selected = nil then Exit;
  Ids := TStringList.Create;
  try
    { The list is made anew after each edit. }
    List := FPicture.View.Find('boundaries');
    for I := 0 to List.Count - 1 do
      if Surrounds(List[I], Selected) then
        Ids.Add(List[I].Find('id').AsString);
    for I := 0 to Ids.Count - 1 do
      if Done(FEditor.DeleteBoundary(Ids[I])) then
        Result := True;
  finally
    Ids.Free;
  end;
end;

function TMindMapView.DeleteSelected: Boolean;
var
  Node: TMapNode;
  Old, Next: string;
begin
  EndEdit;
  if FSelectedLine <> '' then
  begin
    Result := Done(FEditor.DeleteRelationship(FSelectedLine));
    if Result then
      FSelectedLine := '';
    Invalidate;
    Exit;
  end;
  Node := Selected;
  if (Node = nil) or (Node.Parent = nil) then Exit(False);
  Old := Node.Id;
  Next := Node.Parent.Id;
  if Node.Kind <> nkSummary then
    if Node.Index + 1 < Node.Parent.Children.Count then
      Next := TMapNode(Node.Parent.Children[Node.Index + 1]).Id
    else if Node.Index > 0 then
      Next := TMapNode(Node.Parent.Children[Node.Index - 1]).Id;
  { Selected first, because the change is announced within the edit }
  FSelectedId := Next;
  Result := Done(FEditor.Delete(Old));
  if not Result then
    FSelectedId := Old;
  Invalidate;
  if Assigned(FOnSelect) then
    FOnSelect(Self);
end;

function TMindMapView.SetTopicStyle(const Name, Value: string): Boolean;
begin
  EndEdit;
  Result := (Selected <> nil) and Done(FEditor.SetStyle(FSelectedId, Name, Value));
end;

procedure TMindMapView.Connect;
begin
  EndEdit;
  if Selected = nil then Exit;
  FConnectingFrom := FSelectedId;
  Cursor := crCross;
end;

function TMindMapView.ToggleFold: Boolean;
var
  Node: TMapNode;
begin
  EndEdit;
  Node := Selected;
  if (Node = nil) or (Node.Parent = nil) or
    (Node.Children.Count + Node.HiddenCount = 0) then Exit(False);
  Result := Done(FEditor.SetFolded(Node.Id, not Node.Folded));
end;

procedure TMindMapView.Undo;
var
  Id: string;
begin
  EndEdit;
  if not FEditor.Undo(Id) then Exit;
  if FPicture.FindNode(Id) <> nil then
    SelectedId := Id;
  if Selected <> nil then
    MakeVisible(Selected);
end;

procedure TMindMapView.Redo;
var
  Id: string;
begin
  EndEdit;
  if not FEditor.Redo(Id) then Exit;
  if FPicture.FindNode(Id) <> nil then
    SelectedId := Id;
  if Selected <> nil then
    MakeVisible(Selected);
end;

procedure TMindMapView.AddSheet(const SheetTitle, RootTitle: string);
begin
  EndEdit;
  FDocument.AddSheet(SheetTitle, RootTitle);
  FModified := True;
  SheetIndex := FDocument.SheetCount - 1;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TMindMapView.DeleteSheet;
var
  Index: Integer;
begin
  EndEdit;
  if FDocument.SheetCount < 2 then Exit;
  Index := FEditor.SheetIndex;
  { What can be undone counts the sheets as they were. }
  FEditor.ClearUndo;
  if Index > 0 then
    FEditor.SheetIndex := Index - 1;
  FDocument.DeleteSheet(Index);
  FModified := True;
  FConnectingFrom := '';
  FSelectedLine := '';
  Rebuild;
  FSelectedId := FPicture.Root.Id;
  ZoomToFit;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TMindMapView.RenameSheet(const Title: string);
begin
  if not FDocument.RenameSheet(FEditor.SheetIndex, Title) then Exit;
  FModified := True;
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

{ Titles }

procedure TMindMapView.EditTitle;
var
  List: TJson;
  I: Integer;
begin
  if FSelectedLine <> '' then
  begin
    List := FPicture.View.Find('relationships');
    for I := 0 to List.Count - 1 do
      if List[I].Find('id').AsString = FSelectedLine then
        StartEdit(FSelectedLine, List[I].Find('title').AsString, True);
  end
  else if Selected <> nil then
  begin
    MakeVisible(Selected);
    StartEdit(FSelectedId, Selected.Title, False);
  end;
end;

procedure TMindMapView.StartEdit(const Id, Text: string; Line: Boolean);
begin
  EndEdit;
  FEditedId := Id;
  FEditedLine := Line;
  { The memo and the file both end lines with one line feed. }
  SetFieldText(FMemo, Text);
  PlaceMemo;
  FMemo.Visible := True;
  if HandleAllocated and FMemo.CanFocus then
    FMemo.SetFocus;
  FMemo.SelectAll;
end;

procedure TMindMapView.PlaceMemo;
var
  Node: TMapNode;
  W, H, CX, CY: Integer;
begin
  if not Editing then Exit;
  CX := FOldX;
  CY := FOldY;
  W := 200;
  H := 48;
  FMemo.Font.Height := -13;
  Node := FPicture.FindNode(FEditedId);
  if Node <> nil then
  begin
    CX := Round((Node.X + Node.Width / 2) * FScale + FOffsetX);
    CY := Round((Node.Y + Node.Height / 2) * FScale + FOffsetY);
    { Text that is too small to read is not typed that small. }
    FMemo.Font.Height := -EnsureRange(Round(Node.FontSize * FScale), 12, 60);
    FMemo.Font.Style := Node.FontStyle;
    W := Max(160, Round(Node.Width * FScale) + 24);
    H := Max(Round(Node.Height * FScale) + 10, -FMemo.Font.Height * 2 + 10);
  end;
  FMemo.SetBounds(EnsureRange(CX - W div 2, 4, Max(4, ClientWidth - W - 4)),
    EnsureRange(CY - H div 2, 4, Max(4, ClientHeight - H - 4)), W, H);
end;

procedure TMindMapView.EndEdit(Keep: Boolean);
var
  Id, Text: string;
  Node: TMapNode;
  HadFocus: Boolean;
begin
  if not Editing or FEndingEdit then Exit;
  FEndingEdit := True;
  try
    Id := FEditedId;
    Text := FMemo.Text;
    FEditedId := '';
    HadFocus := HandleAllocated and FMemo.Focused;
    if HadFocus and CanFocus then
      SetFocus;
    FMemo.Visible := False;
    if not Keep then Exit;
    if FEditedLine then
      Done(FEditor.RenameRelationship(Id, Text))
    else
    begin
      Node := FPicture.FindNode(Id);
      if (Node <> nil) and (Node.Title <> Text) then
        Done(FEditor.Rename(Id, Text));
    end;
  finally
    FEndingEdit := False;
  end;
end;

procedure TMindMapView.MemoExit(Sender: TObject);
begin
  EndEdit;
end;

procedure TMindMapView.MemoKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  case Key of
    vkReturn:
      { With Shift the title gets another line. }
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
        if FSelectedLine = '' then
          AddChild;
      end;
  end;
end;

{ Places }

function TMindMapView.ToMapX(X: Double): Double;
begin
  Result := (X - FOffsetX) / FScale;
end;

function TMindMapView.ToMapY(Y: Double): Double;
begin
  Result := (Y - FOffsetY) / FScale;
end;

function TMindMapView.FoldAll(Value: Boolean): Boolean;
begin
  EndEdit;
  Result := Done(FEditor.FoldAll(Value));
end;

procedure TMindMapView.SetScale(Value: Double);
begin
  Zoom(Value / FScale, ClientWidth div 2, ClientHeight div 2);
end;

procedure TMindMapView.Zoom(Factor: Double; X, Y: Integer);
var
  MapX, MapY: Double;
begin
  MapX := ToMapX(X);
  MapY := ToMapY(Y);
  FScale := EnsureRange(FScale * Factor, SmallestScale, LargestScale);
  FOffsetX := X - MapX * FScale;
  FOffsetY := Y - MapY * FScale;
  FFitting := False;
  PlaceMemo;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TMindMapView.ZoomToFit;
const
  Edge = 40;
var
  W, H: Double;
begin
  W := Max(1, FPicture.Bounds.Right - FPicture.Bounds.Left);
  H := Max(1, FPicture.Bounds.Bottom - FPicture.Bounds.Top);
  FScale := EnsureRange(Min(Max(40, ClientWidth - 2 * Edge) / W,
    Max(40, ClientHeight - 2 * Edge) / H), SmallestScale, 1);
  FOffsetX := ClientWidth / 2 - (FPicture.Bounds.Left + W / 2) * FScale;
  FOffsetY := ClientHeight / 2 - (FPicture.Bounds.Top + H / 2) * FScale;
  { Stays so until the map is moved, because the control often gets its size later }
  FFitting := True;
  PlaceMemo;
  Invalidate;
  if Assigned(FOnZoom) then
    FOnZoom(Self);
end;

procedure TMindMapView.MakeVisible(Node: TMapNode);
const
  Edge = 24;

  function Shift(First, Last, Room: Double): Double;
  begin
    Result := 0;
    if Last > Room - Edge then
      Result := Room - Edge - Last;
    if First + Result < Edge then
      Result := Edge - First;
  end;

var
  DX, DY: Double;
begin
  DX := Shift(Node.X * FScale + FOffsetX, (Node.X + Node.Width) * FScale + FOffsetX,
    ClientWidth);
  DY := Shift(Node.Y * FScale + FOffsetY, (Node.Y + Node.Height) * FScale + FOffsetY,
    ClientHeight);
  if (DX = 0) and (DY = 0) then Exit;
  FOffsetX := FOffsetX + DX;
  FOffsetY := FOffsetY + DY;
  FFitting := False;
  PlaceMemo;
  Invalidate;
end;

procedure TMindMapView.Resize;
begin
  inherited Resize;
  if FFitting then
    ZoomToFit
  else
    PlaceMemo;
end;

{ The topic that is next in a direction. What is off to the side counts more. }
procedure TMindMapView.SelectNear(DX, DY: Integer);
var
  Node, Best, Start: TMapNode;
  I: Integer;
  AX, AY, Along, Aside, Cost, Least: Double;
begin
  Start := Selected;
  if Start = nil then
  begin
    SelectedId := FPicture.Root.Id;
    Exit;
  end;
  Best := nil;
  Least := 0;
  for I := 0 to FPicture.NodeCount - 1 do
  begin
    Node := FPicture.Nodes[I];
    if Node = Start then Continue;
    { From edge to edge, so that a wide topic is not far away }
    AX := Max(0, Max(Node.X - Start.X - Start.Width, Start.X - Node.X - Node.Width));
    AY := Max(0, Max(Node.Y - Start.Y - Start.Height, Start.Y - Node.Y - Node.Height));
    if DX <> 0 then
    begin
      if (Node.X + Node.Width / 2 - Start.X - Start.Width / 2) * DX <= 0 then Continue;
      if AX = 0 then Continue;
      Along := AX;
      Aside := AY + Abs(Node.Y + Node.Height / 2 - Start.Y - Start.Height / 2) * 0.1;
    end
    else
    begin
      if (Node.Y + Node.Height / 2 - Start.Y - Start.Height / 2) * DY <= 0 then Continue;
      if (AY = 0) and (AX > 0) then Continue;
      Along := AY;
      Aside := AX + Abs(Node.X + Node.Width / 2 - Start.X - Start.Width / 2) * 0.1;
    end;
    Cost := Along + Aside * 3;
    if (Best = nil) or (Cost < Least) then
    begin
      Best := Node;
      Least := Cost;
    end;
  end;
  if Best = nil then Exit;
  SelectedId := Best.Id;
  MakeVisible(Best);
end;

{ Input }

function TMindMapView.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := (Shift * [ssCtrl, ssMeta, ssAlt] = []) and
    ((Key = vkReturn) or (Key = vkTab) and not (ssShift in Shift) or
    (Key = vkEscape) and Connecting);
end;

procedure TMindMapView.KeyDown(var Key: Word; Shift: TShiftState);
var
  Pressed: Word;
begin
  inherited KeyDown(Key, Shift);
  if Shift * [ssCtrl, ssMeta, ssAlt] <> [] then Exit;
  Pressed := Key;
  Key := 0;
  case Pressed of
    vkTab: AddChild;
    vkReturn: AddSibling(not (ssShift in Shift));
    vkSpace, vkF2: EditTitle;
    vkDelete, vkBack: DeleteSelected;
    vkLeft: SelectNear(-1, 0);
    vkRight: SelectNear(1, 0);
    vkUp: SelectNear(0, -1);
    vkDown: SelectNear(0, 1);
    vkHome: SelectedId := FPicture.Root.Id;
    vkEscape:
      if Connecting then
      begin
        FConnectingFrom := '';
        Cursor := crDefault;
      end
      else
        Key := Pressed;
  else
    Key := Pressed;
  end;
end;

procedure TMindMapView.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Node, Knob: TMapNode;
  Line, First: string;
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
  Knob := FPicture.KnobAt(ToMapX(X), ToMapY(Y), Selected);
  Node := FPicture.NodeAt(ToMapX(X), ToMapY(Y));
  if Connecting and (Button = mbLeft) then
  begin
    First := FConnectingFrom;
    FConnectingFrom := '';
    Cursor := crDefault;
    if (Node <> nil) and (Node.Id <> First) then
    begin
      Line := FEditor.AddRelationship(First, Node.Id, '');
      if Done(Line <> '') then
        FSelectedLine := Line;
    end;
    Exit;
  end;
  if (Knob <> nil) and (Button = mbLeft) then
  begin
    SelectedId := Knob.Id;
    ToggleFold;
    Exit;
  end;
  if Node <> nil then
  begin
    SelectedId := Node.Id;
    if (Button = mbLeft) and (Shift * [ssCtrl, ssMeta] <> []) and (Node.Link <> '') and
      Assigned(FOnLink) then
    begin
      FOnLink(Self, Node.Link);
      Exit;
    end;
  end
  else
  begin
    Line := FPicture.RelationshipAt(ToMapX(X), ToMapY(Y), 6 / FScale);
    if Line <> '' then
    begin
      SelectedId := '';
      FSelectedLine := Line;
      Invalidate;
    end
    else if Button = mbLeft then
      FPanning := True;
  end;
  FPressed := Button = mbLeft;
  inherited MouseDown(Button, Shift, X, Y);
end;

procedure TMindMapView.MouseMove(Shift: TShiftState; X, Y: Integer);
begin
  inherited MouseMove(Shift, X, Y);
  if not FPressed then Exit;
  if FPanning then
  begin
    FOffsetX := FOffsetX + X - FOldX;
    FOffsetY := FOffsetY + Y - FOldY;
    FFitting := False;
    Invalidate;
  end
  else if not FDragging and (Selected <> nil) and (Selected.Kind in [nkMain, nkSub]) and
    (Hypot(X - FDownX, Y - FDownY) > DragDistance) then
    FDragging := True;
  FOldX := X;
  FOldY := Y;
  if FDragging then
  begin
    FindDropPlace(ToMapX(X), ToMapY(Y));
    Invalidate;
  end;
end;

procedure TMindMapView.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  Dropping: Boolean;
begin
  { A click on the ground, without moving it, selects nothing. }
  if FPanning and (Abs(X - FDownX) + Abs(Y - FDownY) < 3) then
    SelectedId := '';
  Dropping := FDragging and (Button = mbLeft);
  FPressed := False;
  FPanning := False;
  FDragging := False;
  if Dropping then
    DropBranch;
  Invalidate;
  inherited MouseUp(Button, Shift, X, Y);
end;

procedure TMindMapView.DblClick;
begin
  inherited DblClick;
  FPressed := False;
  FDragging := False;
  if (FSelectedLine <> '') or
    (FPicture.NodeAt(ToMapX(FDownX), ToMapY(FDownY)) <> nil) then
    EditTitle;
end;

function TMindMapView.DoMouseWheel(Shift: TShiftState; WheelDelta: Integer;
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

procedure TMindMapView.DoEnter;
begin
  inherited DoEnter;
  Invalidate;
end;

procedure TMindMapView.DoExit;
begin
  inherited DoExit;
  Invalidate;
end;

{ Dragging }

procedure TMindMapView.FindDropPlace(X, Y: Double);
var
  Node, Above: TMapNode;
  Share: Double;
begin
  FDropTarget := nil;
  FDropPlace := dpNone;
  Node := FPicture.NodeAt(X, Y);
  if (Node = nil) or (Node.Kind = nkSummary) then Exit;
  { Not into its own branch }
  Above := Node;
  while Above <> nil do
  begin
    if Above.Id = FSelectedId then Exit;
    Above := Above.Parent;
  end;
  FDropTarget := Node;
  FDropPlace := dpInside;
  if Node.Parent = nil then Exit;
  if (FPicture.Layout = mlDown) or ((FPicture.Layout = mlTimeline) and (Node.Level = 1)) then
    Share := (X - Node.X) / Node.Width
  else
    Share := (Y - Node.Y) / Node.Height;
  if Share < 0.25 then
    FDropPlace := dpBefore
  else if Share > 0.75 then
    FDropPlace := dpAfter;
end;

procedure TMindMapView.DropBranch;
var
  Target, Node: TMapNode;
  Index: Integer;
  Id: string;
begin
  Target := FDropTarget;
  Node := Selected;
  if (Target = nil) or (Node = nil) then Exit;
  Id := Node.Id;
  if FDropPlace = dpInside then
    Done(FEditor.Move(Id, Target.Id))
  else
  begin
    Index := Target.Index + Ord(FDropPlace = dpAfter);
    { The place is counted without the topic that moves. }
    if (Node.Parent = Target.Parent) and (Node.Index < Index) then
      Dec(Index);
    Done(FEditor.Move(Id, Target.Parent.Id, Index));
  end;
  FDropTarget := nil;
  FDropPlace := dpNone;
end;

{ Drawing }

procedure TMindMapView.DrawFrame(Canvas: TVectorCanvas; Node: TMapNode;
  Distance, Width: Double);
var
  Path: TVectorPath;
begin
  Path := TVectorPath.Create;
  try
    Path.RoundRect(Node.X - Distance, Node.Y - Distance, Node.Width + 2 * Distance,
      Node.Height + 2 * Distance, Min(Max(Node.Radius, 3), Node.Height / 2) + Distance);
    Canvas.FillColor := clNone;
    Canvas.StrokeWidth := Width;
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure TMindMapView.DrawDropPlace(Canvas: TVectorCanvas);
var
  Path: TVectorPath;
  Along: Double;
  Beside: Boolean;
begin
  if FDropTarget = nil then Exit;
  if FDropPlace = dpInside then
  begin
    DrawFrame(Canvas, FDropTarget, 3, 2.5);
    Exit;
  end;
  Beside := (FPicture.Layout = mlDown) or
    ((FPicture.Layout = mlTimeline) and (FDropTarget.Level = 1));
  Path := TVectorPath.Create;
  try
    with FDropTarget do
      if Beside then
      begin
        Along := X - 6;
        if FDropPlace = dpAfter then
          Along := X + Width + 6;
        Path.MoveTo(Along, Y);
        Path.LineTo(Along, Y + Height);
      end
      else
      begin
        Along := Y - 3;
        if FDropPlace = dpAfter then
          Along := Y + Height + 3;
        Path.MoveTo(X, Along);
        Path.LineTo(X + Width, Along);
      end;
    Canvas.FillColor := clNone;
    Canvas.StrokeWidth := 3;
    Canvas.DrawPath(Path);
  finally
    Path.Free;
  end;
end;

procedure TMindMapView.Paint;
var
  Drawing: TVectorCanvas;
  Ground, Accent: TColor;
begin
  Ground := MapColor(FPicture.Look.Ground, clWindow);
  Canvas.Brush.Style := bsSolid;
  Canvas.Brush.Color := Ground;
  Canvas.FillRect(Rect(0, 0, ClientWidth, ClientHeight));
  Drawing := TVectorCanvas.Create(Canvas);
  try
    Drawing.Scale := FScale;
    Drawing.OffsetX := FOffsetX;
    Drawing.OffsetY := FOffsetY;
    FPicture.Draw(Drawing, MapRect(ToMapX(0), ToMapY(0), ToMapX(ClientWidth),
      ToMapY(ClientHeight)));
    Accent := AccentColor;
    if (Ground and $FF) + ((Ground shr 8) and $FF) + ((Ground shr 16) and $FF) < 384 then
      Accent := LightAccentColor;
    Drawing.StrokeColor := Accent;
    if FDragging then
      DrawDropPlace(Drawing)
    else if (Selected <> nil) and (Selected.Children.Count > 0) and
      (Selected.Parent <> nil) then
      FPicture.DrawKnob(Drawing, Selected);
    Drawing.StrokeColor := Accent;
    if Selected <> nil then
    begin
      { Weaker while the keyboard is elsewhere }
      if not Focused then
        Drawing.SetDash([4, 3]);
      DrawFrame(Drawing, Selected, 3, 2 / Max(FScale, 0.5));
      Drawing.SetDash([]);
    end;
    if FSelectedLine <> '' then
      FPicture.DrawHandles(Drawing, FSelectedLine, Accent);
    if FOutsideColor <> clNone then
    begin
      Drawing.Scale := 1;
      Drawing.OffsetX := 0;
      Drawing.OffsetY := 0;
      DrawCorners(Drawing, 0, 0, ClientWidth, ClientHeight, 10, FOutsideColor, UiBorder);
    end;
  finally
    Drawing.Free;
  end;
end;

end.
