{ A presentation that can be changed. Every change goes to the XML of the file, so that all that
  this program does not know stays as it was. From index.ts, insert.ts, layout.ts and
  table-edit.ts of packages/pptx-engine. }
unit Office.Slide.Document;

{$mode objfpc}{$H+}{$modeswitch advancedrecords}

interface

uses
  SysUtils, Classes, Math, Contnrs, Office.Drawio.Xml, Office.Word.Package, Office.Slide.Shapes,
  Office.Slide.Theme, Office.Slide.TableStyle, Office.Slide.Reader, Office.Slide.Text,
  Office.Slide.Nodes;

type
  TNodePaths = array of TNodePath;

  { One slide as it was read last }
  TSlidePage = class
  public
    { Another one whenever the slide is read again }
    Mark: Integer;
    PartName, LayoutPart, MasterPart: string;
    Root: TXmlNode;
    Theme: TSlideTheme;
    Items, Decorations: TSlideItems;
    Back: TSlideFill;
    { The slide says itself what is behind it. }
    HasOwnBack: Boolean;
    IsHidden: Boolean;
    Number: Integer;
    constructor Create(AFindPart: TFindPart);
    destructor Destroy; override;
    { The item with this path, also inside of groups. Nil when there is none. }
    function Find(const Path: TNodePath): TSlideItem;
    { The group around an item. Nil for an item of the slide itself. }
    function GroupOf(const Path: TNodePath): TSlideItem;
  end;

  { A place in the text of a shape or of a cell }
  TTextPlace = record
    Item: TNodePath;
    { -1 for a shape }
    Row, Cell: Integer;
    { Offset counts the bytes of the paragraph. }
    Para, Offset: Integer;
  end;

  TSlideLayoutInfo = record
    PartName, Name: string;
    { The file does not have it yet. }
    IsBuiltIn: Boolean;
  end;
  TSlideLayouts = array of TSlideLayoutInfo;

  TShapeOrder = (soFront, soForward, soBackward, soBack);
  TAlignItems = (aiLeft, aiCenter, aiRight, aiTop, aiMiddle, aiBottom);
  TTableChange = (tcRowAbove, tcRowBelow, tcColumnLeft, tcColumnRight, tcDeleteRow,
    tcDeleteColumn, tcMergeRight, tcMergeDown, tcSplit);
  { Changes of the kinds after the first are one step when they follow each other. }
  TEditKind = (ekOther, ekType, ekErase, ekNudge);

  TSlideDocument = class
  private
    type
      TState = record
        Parts: TWordParts;
        Slide: Integer;
        Selected: TNodePaths;
        Anchor, Caret: TTextPlace;
        HasCaret: Boolean;
      end;
      TStates = array of TState;
  private
    FPool: TXmlPool;
    FPackage: TWordPackage;
    FEditor: TBodyEditor;
    FSlides, FSlideIds: TStringList;
    FPages: TObjectList;
    FSaved: TWordParts;
    FUndo, FRedo: TStates;
    FEditDepth: Integer;
    { What several steps that become one began with }
    FGroupUndo: TStates;
    FGroupState: TState;
    FGroupDepth, FGroupVersion: Integer;
    FStep: Int64;
    FLastKind: TEditKind;
    FLastPlace: TTextPlace;
    { The roots that every slide takes something from }
    FShared: TXmlNodes;
    FCurrent: Integer;
    FSelected: TNodePaths;
    FAnchor, FCaret: TTextPlace;
    FHasCaret: Boolean;
    FPending: TRunChange;
    FMetrics: TSlideMetrics;
    FVersion: Integer;
    FOnChange: TNotifyEvent;
    FWidth, FHeight: Double;
    procedure ReadPresentation;
    procedure Refresh;
    procedure Announce;
    function State: TState;
    procedure Restore(const AState: TState);
    function GetPage(Index: Integer): TSlidePage;
    function GetModified: Boolean;
    procedure SetCurrent(Value: Integer);
    function ReadPage(Index: Integer): TSlidePage;
    procedure ReadDecorations(Page: TSlidePage; Layout, Master: TXmlNode; const Place: TReadPlace);
    { Nodes that belong to the change that is being made }
    function OwnRoot(const PartName: string): TXmlNode;
    function OwnAt(const Path: TNodePath): TXmlNode;
    { What is shown of an item, which may be one of several versions of it }
    function OwnItem(const Path: TNodePath): TXmlNode;
    function OwnLook(Node: TXmlNode): TXmlNode;
    { The p:xfrm or a:xfrm of an item, made when there is none }
    function OwnFrame(Node: TXmlNode; Old: TSlideItem): TXmlNode;
    function OwnBody(const Place: TTextPlace): TXmlNode;
    procedure OwnRows(const Path: TNodePath; out Table: TXmlNode; out Rows: TXmlNodes);
    function OwnCell(Row: TXmlNode; Index: Integer): TXmlNode;
    function OwnSlideList: TXmlNode;
    procedure EraseSelected;
    procedure FitText(const Place: TTextPlace);
    { Calls Method for every text that is selected, with the first and last place in it }
    type
      TTextMethod = procedure(const First, Last: TTextPlace) of object;
    procedure EachText(Method: TTextMethod);
    procedure ChangeRunsAt(const First, Last: TTextPlace);
    procedure ChangeParasAt(const First, Last: TTextPlace);
    var
      FRunChange: TRunChange;
      FParaChange: TParaChange;
    function AddItem(Node: TXmlNode): TNodePath;
    procedure SelectNew(const Path: TNodePath);
    function NextShapeId: Integer;
    procedure SetFrameOf(const Path: TNodePath; X, Y, W, H: Double; KeepSize: Boolean = False);
    procedure FitTable(Old: TSlideItem; W, H: Double);
    procedure FollowConnectors;
    procedure RemoveUnused(const Names: array of string);
    { Returns the name of the new part. }
    function InsertSlide(Root: TXmlNode; After: Integer): string;
    function LayoutHolders(const PartName: string): TXmlNodes;
    function LayoutPartOf(const Layout: TSlideLayoutInfo): string;
    procedure ChangeCells(const Path: TNodePath; Node: TXmlNode; const Anchor: string);
    function TreePath: TNodePath;
    function FoundItems: TFPList;
  public
    { Raises EWordFile, ESlideFile, EZipError or EXmlError }
    constructor Create(const Bytes: TBytes);
    constructor CreateNew;
    destructor Destroy; override;
    function Save: TBytes;
    procedure MarkSaved;
    procedure Undo;
    procedure Redo;
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    { What happens between these is one step. }
    procedure BeginEdit(Kind: TEditKind = ekOther);
    procedure EndEdit;
    { Several steps that are undone at once. Each one sees what those before have made. }
    procedure BeginGroup;
    procedure EndGroup;

    { Slides }
    function SlideCount: Integer;
    { The new slide stands behind the current one, and becomes current. }
    procedure AddSlide(const Layout: TSlideLayoutInfo);
    procedure DuplicateSlide;
    { The last one stays. }
    procedure DeleteSlide;
    procedure MoveSlide(FromIndex, ToIndex: Integer);
    procedure SetSlideHidden(Value: Boolean);
    procedure SetLayout(const Layout: TSlideLayoutInfo);
    { NoColor takes the background of the layout again. }
    procedure SetBackground(Color: TSlideColor; ForAll: Boolean = False);
    procedure SetSlideSize(AWidth, AHeight: Double);
    function Layouts: TSlideLayouts;
    function LayoutOf(Index: Integer): string;

    { What is selected }
    procedure Select(const Path: TNodePath; Extend: Boolean = False);
    procedure SelectAll;
    procedure ClearSelection;
    function IsSelected(const Path: TNodePath): Boolean;
    { The only item that is selected, or nil }
    function SelectedItem: TSlideItem;
    { The cells between the two ends of a selection. False when the caret is in no table. }
    function SelectedCells(out Row1, Cell1, Row2, Cell2: Integer): Boolean;

    { Items }
    procedure AddShape(const Preset: string; X, Y, W, H: Double; FlipH: Boolean = False;
      FlipV: Boolean = False);
    procedure AddTextBox(X, Y, W, H: Double);
    { False for a kind of picture that is not known }
    function AddPicture(const Extension: string; const Data: TBytes; X, Y, W,
      H: Double): Boolean;
    procedure AddTable(Rows, Cols: Integer; X, Y, W, H: Double);
    procedure DeleteSelected;
    procedure DuplicateSelected(DX, DY: Double);
    { In the space of the group around it }
    procedure SetFrame(const Path: TNodePath; X, Y, W, H, Rotation: Double; FlipH,
      FlipV: Boolean);
    procedure MoveSelected(DX, DY: Double; Kind: TEditKind = ekOther);
    procedure SetAdjustOf(const Path: TNodePath; const Name: string; Value: Double);
    procedure Reorder(Order: TShapeOrder);
    procedure Group;
    procedure Ungroup;
    procedure AlignSelected(How: TAlignItems);
    procedure DistributeSelected(Vertical: Boolean);
    procedure SetFill(Color: TSlideColor);
    { A width of 0, no color and no dash leave each as it is. }
    procedure SetStroke(Color: TSlideColor; W: Double = 0; const Dash: string = '');
    procedure ClearStroke;
    procedure SetPreset(const Preset: string);
    { The items as text, for another place, and back }
    function CopySelected: string;
    function PasteItems(const Text: string): Boolean;

    { Text }
    procedure SetCaret(const Place: TTextPlace; Extend: Boolean = False);
    procedure LeaveText;
    function BodyAt(const Place: TTextPlace; out Body: TSlideBody): Boolean;
    function ParagraphLength(const Place: TTextPlace): Integer;
    function HasTextSelection: Boolean;
    procedure OrderedSelection(out First, Last: TTextPlace);
    function SelectedText: string;
    function MoveCaret(const From: TTextPlace; Forward, ByWord: Boolean): TTextPlace;
    { A line feed begins a paragraph, and #11 a line. }
    procedure TypeText(const Text: string; Kind: TEditKind = ekType);
    procedure Erase(Forward, ByWord: Boolean);
    procedure FormatText(const Change: TRunChange);
    procedure FormatParagraphs(const Change: TParaChange);
    { t, ctr or b }
    procedure SetTextAnchor(const Anchor: string);
    { The look at the caret, or of the first letters of what is selected }
    function LookOf(out Run: TSlideRun; out Para: TSlideParagraph; out Anchor: string): Boolean;
    function FindText(const Text: string; Forward: Boolean): Boolean;
    { Returns how many were replaced }
    function ReplaceAll(const Text, NewText: string): Integer;

    { Tables }
    function CanChangeTable(Change: TTableChange): Boolean;
    function ChangeTable(Change: TTableChange): Boolean;
    procedure SetTableStyle(const Id: string);
    procedure SetTableFlag(Flag: TTableFlag; Value: Boolean);
    procedure SetColumnWidth(const Path: TNodePath; Col: Integer; W: Double);
    procedure SetRowHeight(const Path: TNodePath; Row: Integer; H: Double);
    { Goes to the next cell, and adds a row behind the last one }
    procedure NextCell(Forward: Boolean);

    function Media(const PartName: string): TBytes;
    { Changes when the name stands for other bytes than before }
    function MediaMark(const PartName: string): Pointer;
    property Pages[Index: Integer]: TSlidePage read GetPage; default;
    property Current: Integer read FCurrent write SetCurrent;
    property Selected: TNodePaths read FSelected;
    property HasCaret: Boolean read FHasCaret;
    property Caret: TTextPlace read FCaret;
    property Anchor: TTextPlace read FAnchor;
    { EMU }
    property Width: Double read FWidth;
    property Height: Double read FHeight;
    property Modified: Boolean read GetModified;
    { Grows with every change }
    property Version: Integer read FVersion;
    property Package: TWordPackage read FPackage;
    { For boxes that grow with their text. Belongs to who sets it. }
    property Metrics: TSlideMetrics read FMetrics write FMetrics;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

function TextPlace(const Item: TNodePath; Para, Offset: Integer; Row: Integer = -1;
  Cell: Integer = -1): TTextPlace;
{ They are in the same shape or the same cell. }
function InSameText(const A, B: TTextPlace): Boolean;
function ComparePlaces(const A, B: TTextPlace): Integer;
function TextOfParagraph(const Para: TSlideParagraph): string;

implementation

uses
  Office.ZipArchive, Office.Word.Types, Office.Slide.Blank;

const
  UndoSteps = 200;
  SlideType = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
  LayoutType = 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml';
  SlideSpaces = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  EmptyTree = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>' +
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
  Letters = '<arti-office-slide-items>';

type
  TBuiltInPlace = record
    Kind, Index: string;
    X, Y, W, H: Integer;
  end;
  TBuiltInLayout = record
    Name, Kind: string;
    Count: Integer;
    Places: array[0..2] of TBuiltInPlace;
  end;
  TTextPlaces = array of TTextPlace;

const
  { The layouts that everybody knows, for files that have none, on a slide of 12192000 to 6858000 }
  BuiltInLayouts: array[0..5] of TBuiltInLayout = (
    (Name: 'Title Slide'; Kind: 'title'; Count: 2; Places: (
      (Kind: 'ctrTitle'; Index: ''; X: 1524000; Y: 1122363; W: 9144000; H: 2387600),
      (Kind: 'subTitle'; Index: '1'; X: 1524000; Y: 3602038; W: 9144000; H: 1655762),
      (Kind: ''; Index: ''; X: 0; Y: 0; W: 0; H: 0))),
    (Name: 'Title and Content'; Kind: 'obj'; Count: 2; Places: (
      (Kind: 'title'; Index: ''; X: 838200; Y: 365125; W: 10515600; H: 1325563),
      (Kind: 'body'; Index: '1'; X: 838200; Y: 1825625; W: 10515600; H: 4351338),
      (Kind: ''; Index: ''; X: 0; Y: 0; W: 0; H: 0))),
    (Name: 'Section Header'; Kind: 'secHead'; Count: 2; Places: (
      (Kind: 'title'; Index: ''; X: 831850; Y: 1709738; W: 10515600; H: 2852737),
      (Kind: 'body'; Index: '1'; X: 831850; Y: 4589463; W: 10515600; H: 1500187),
      (Kind: ''; Index: ''; X: 0; Y: 0; W: 0; H: 0))),
    (Name: 'Two Content'; Kind: 'twoObj'; Count: 3; Places: (
      (Kind: 'title'; Index: ''; X: 838200; Y: 365125; W: 10515600; H: 1325563),
      (Kind: 'body'; Index: '1'; X: 838200; Y: 1825625; W: 5181600; H: 4351338),
      (Kind: 'body'; Index: '2'; X: 6172200; Y: 1825625; W: 5181600; H: 4351338))),
    (Name: 'Title Only'; Kind: 'titleOnly'; Count: 1; Places: (
      (Kind: 'title'; Index: ''; X: 838200; Y: 365125; W: 10515600; H: 1325563),
      (Kind: ''; Index: ''; X: 0; Y: 0; W: 0; H: 0),
      (Kind: ''; Index: ''; X: 0; Y: 0; W: 0; H: 0))),
    (Name: 'Blank'; Kind: 'blank'; Count: 0; Places: (
      (Kind: ''; Index: ''; X: 0; Y: 0; W: 0; H: 0),
      (Kind: ''; Index: ''; X: 0; Y: 0; W: 0; H: 0),
      (Kind: ''; Index: ''; X: 0; Y: 0; W: 0; H: 0))));

{ Places }

function TextPlace(const Item: TNodePath; Para, Offset, Row, Cell: Integer): TTextPlace;
begin
  Result.Item := Copy(Item);
  Result.Row := Row;
  Result.Cell := Cell;
  Result.Para := Para;
  Result.Offset := Offset;
end;

function InSameText(const A, B: TTextPlace): Boolean;
begin
  Result := SamePath(A.Item, B.Item) and (A.Row = B.Row) and (A.Cell = B.Cell);
end;

function ComparePlaces(const A, B: TTextPlace): Integer;
begin
  Result := A.Row - B.Row;
  if Result = 0 then
    Result := A.Cell - B.Cell;
  if Result = 0 then
    Result := A.Para - B.Para;
  if Result = 0 then
    Result := A.Offset - B.Offset;
end;

function TextOfParagraph(const Para: TSlideParagraph): string;
var
  R: Integer;
begin
  Result := '';
  for R := 0 to High(Para.Runs) do
    Result := Result + Para.Runs[R].Text;
end;

function ParentPath(const Path: TNodePath): TNodePath;
begin
  Result := Copy(Path, 0, Length(Path) - 1);
end;

function IsBefore(const A, B: TNodePath): Boolean;
var
  N: Integer;
begin
  for N := 0 to Min(High(A), High(B)) do
    if A[N] <> B[N] then
      Exit(A[N] < B[N]);
  Result := Length(A) < Length(B);
end;

{ In the order of the file }
function SortedPaths(const Paths: TNodePaths): TNodePaths;
var
  I, K: Integer;
  Swap: TNodePath;
begin
  Result := Copy(Paths);
  for I := 1 to High(Result) do
    for K := I downto 1 do
      if IsBefore(Result[K], Result[K - 1]) then
      begin
        Swap := Result[K];
        Result[K] := Result[K - 1];
        Result[K - 1] := Swap;
      end;
end;

{ TSlidePage }

var
  PageCount: Integer = 0;

constructor TSlidePage.Create(AFindPart: TFindPart);
begin
  inherited Create;
  Inc(PageCount);
  Mark := PageCount;
  Theme := TSlideTheme.Create(AFindPart);
  Items := TSlideItems.Create(True);
  Decorations := TSlideItems.Create(True);
end;

destructor TSlidePage.Destroy;
begin
  Decorations.Free;
  Items.Free;
  Theme.Free;
  inherited;
end;

function TSlidePage.Find(const Path: TNodePath): TSlideItem;

  function Search(Item: TSlideItem): TSlideItem;
  var
    I: Integer;
  begin
    if SamePath(Item.Path, Path) then
      Exit(Item);
    Result := nil;
    if (Item.Kind = ikGroup) and (Length(Path) > Length(Item.Path)) then
      for I := 0 to Item.Count - 1 do
      begin
        Result := Search(Item[I]);
        if Result <> nil then Exit;
      end;
  end;

var
  I: Integer;
begin
  Result := nil;
  for I := 0 to Items.Count - 1 do
  begin
    Result := Search(Items[I]);
    if Result <> nil then Exit;
  end;
end;

function TSlidePage.GroupOf(const Path: TNodePath): TSlideItem;

  function Search(Item: TSlideItem): TSlideItem;
  var
    I: Integer;
  begin
    Result := nil;
    for I := 0 to Item.Count - 1 do
    begin
      if SamePath(Item[I].Path, Path) then
        Exit(Item);
      Result := Search(Item[I]);
      if Result <> nil then Exit;
    end;
  end;

var
  I: Integer;
begin
  Result := nil;
  for I := 0 to Items.Count - 1 do
  begin
    Result := Search(Items[I]);
    if Result <> nil then Exit;
  end;
end;

{ TSlideDocument }

constructor TSlideDocument.Create(const Bytes: TBytes);
begin
  inherited Create;
  FPool := TXmlPool.Create;
  FEditor := TBodyEditor.Create(FPool, 0, 1);
  FSlides := TStringList.Create;
  FSlideIds := TStringList.Create;
  FPages := TObjectList.Create(True);
  FPackage := TWordPackage.Create(Bytes, FPool, 'p:presentation', 'ppt/presentation.xml');
  ReadPresentation;
  { A file that cannot be read says so now. }
  if FSlides.Count > 0 then
    GetPage(0);
  FStep := 1;
  MarkSaved;
end;

constructor TSlideDocument.CreateNew;
begin
  Create(BlankSlides(Now));
end;

destructor TSlideDocument.Destroy;
begin
  FPages.Free;
  FPackage.Free;
  FSlideIds.Free;
  FSlides.Free;
  FEditor.Free;
  FPool.Free;
  inherited;
end;

procedure TSlideDocument.ReadPresentation;
var
  Root, Item: TXmlNode;
  Name: string;
begin
  Root := FPackage.Root(FPackage.MainName);
  if Root = nil then
    raise ESlideFile.Create('no presentation');
  FSlides.Clear;
  FSlideIds.Clear;
  if Root.Child('p:sldIdLst') <> nil then
    for Item in Root.Child('p:sldIdLst').Items do
      if Item.Name = 'p:sldId' then
      begin
        Name := FPackage.Target(FPackage.MainName, Item.Attribute('r:id'));
        if (Name <> '') and FPackage.Has(Name) then
        begin
          FSlides.Add(Name);
          FSlideIds.Add(Item.Attribute('r:id'));
        end;
      end;
  FWidth := EmuOf(Root.Child('p:sldSz'), 'cx', 0);
  FHeight := EmuOf(Root.Child('p:sldSz'), 'cy', 0);
  if FWidth <= 0 then
    FWidth := 9144000;
  if FHeight <= 0 then
    FHeight := 6858000;
end;

function TSlideDocument.SlideCount: Integer;
begin
  Result := FSlides.Count;
end;

function TSlideDocument.MediaMark(const PartName: string): Pointer;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to High(FPackage.Parts) do
    if FPackage.Parts[I].Name = PartName then
      Exit(Pointer(FPackage.Parts[I].Data));
end;

function TSlideDocument.Media(const PartName: string): TBytes;
begin
  Result := FPackage.Read(PartName);
end;

{ Reading }

{ on, off or empty }
function FooterState(Root: TXmlNode; const Kind: string): string;
begin
  case AttributeAt(Root, 'p:hf', Kind) of
    '1', 'true': Result := 'on';
    '0', 'false': Result := 'off';
  else
    Result := '';
  end;
end;

function IsOff(Root: TXmlNode; const Name: string): Boolean;
begin
  Result := (Root <> nil) and ((Root.Attribute(Name) = '0') or (Root.Attribute(Name) = 'false'));
end;

procedure SetNumber(Item: TSlideItem; Number: Integer);
var
  I, R: Integer;
begin
  for I := 0 to High(Item.Body.Paragraphs) do
    for R := 0 to High(Item.Body.Paragraphs[I].Runs) do
      if Item.Body.Paragraphs[I].Runs[R].Field = 'slidenum' then
        Item.Body.Paragraphs[I].Runs[R].Text := IntToStr(Number);
  for I := 0 to Item.Count - 1 do
    SetNumber(Item[I], Number);
end;

function HasHolder(Root: TXmlNode; const Kind: string): Boolean;
var
  Item: TXmlNode;
begin
  Result := False;
  if Root = nil then Exit;
  if Root.Name = 'p:ph' then
    Exit(Root.Attribute('type') = Kind);
  for Item in Root.Items do
    if (Item.Kind = xnElement) and HasHolder(Item, Kind) then
      Exit(True);
end;

{ What the slide shows of its master and its layout }
procedure TSlideDocument.ReadDecorations(Page: TSlidePage; Layout, Master: TXmlNode;
  const Place: TReadPlace);
const
  Kinds: array[0..2] of string = ('ftr', 'sldNum', 'dt');
var
  Shown: array[0..2] of Boolean;
  I: Integer;
  HidesAll: Boolean;
  Other: TReadPlace;

  procedure Take(Root: TXmlNode; HideShapes, IsMaster: Boolean);
  var
    Reader: TSlideReader;
    All: TSlideItems;
    J, N: Integer;
    Keep: Boolean;
  begin
    All := TSlideItems.Create(True);
    Reader := TSlideReader.Create(FPackage, Page.Theme, Other,
      FPackage.Root('ppt/tableStyles.xml'));
    try
      Reader.ReadItems(Root, All);
      J := 0;
      while J < All.Count do
      begin
        Keep := (All[J].Kind <> ikHidden) and not HideShapes and (All[J].Holder = '');
        for N := 0 to 2 do
          if (All[J].Holder = Kinds[N]) and Shown[N] and not (IsMaster and
            HasHolder(Layout, Kinds[N])) then
            Keep := True;
        if Keep then
        begin
          SetNumber(All[J], Page.Number);
          Page.Decorations.Add(All.Extract(All[J]));
        end
        else
          Inc(J);
      end;
    finally
      Reader.Free;
      All.Free;
    end;
  end;

begin
  for I := 0 to 2 do
    Shown[I] := ((FooterState(Layout, Kinds[I]) = 'on') or
      (FooterState(Master, Kinds[I]) = 'on')) and (FooterState(Layout, Kinds[I]) <> 'off') and
      (FooterState(Master, Kinds[I]) <> 'off') and not HasHolder(Page.Root, Kinds[I]);
  HidesAll := IsOff(Page.Root, 'showMasterSp');
  if Master <> nil then
  begin
    { What stands on the master inherits nothing from it. }
    Other := Default(TReadPlace);
    Other.Part := Page.MasterPart;
    Other.Usual := Place.Usual;
    Take(Master, HidesAll or IsOff(Layout, 'showMasterSp'), True);
  end;
  if Layout <> nil then
  begin
    Other := Place;
    Other.Part := Page.LayoutPart;
    Other.Layout := nil;
    Take(Layout, HidesAll, False);
  end;
end;

function TSlideDocument.ReadPage(Index: Integer): TSlidePage;
var
  Layout, Master, Map, Layer: TXmlNode;
  Place: TReadPlace;
  Reader: TSlideReader;
  Part: string;
  I: Integer;

  function MapIn(Root: TXmlNode): TXmlNode;
  begin
    Result := NodeAt(Root, 'p:clrMapOvr/a:overrideClrMapping');
  end;

  function StyleIn(const Name: string): TSlideStyle;
  begin
    Result := ReadPage.Theme.ReadStyle(NodeAt(Master, 'p:txStyles/' + Name),
      ReadPage.MasterPart);
  end;

begin
  Result := TSlidePage.Create(@FPackage.Target);
  try
    Result.PartName := FSlides[Index];
    Result.Number := Index + 1;
    Result.Root := FPackage.Root(Result.PartName);
    if Result.Root = nil then
      raise ESlideFile.Create('no slide');
    Result.LayoutPart := FPackage.RelatedPart(Result.PartName, 'slideLayout');
    Layout := nil;
    Master := nil;
    if Result.LayoutPart <> '' then
    begin
      Layout := FPackage.Root(Result.LayoutPart);
      Result.MasterPart := FPackage.RelatedPart(Result.LayoutPart, 'slideMaster');
    end;
    if Result.MasterPart <> '' then
    begin
      Master := FPackage.Root(Result.MasterPart);
      Part := FPackage.RelatedPart(Result.MasterPart, 'theme');
      if Part <> '' then
      begin
        Result.Theme.PartName := Part;
        Result.Theme.Read(FPackage.Root(Part));
      end;
    end;
    Part := FPackage.RelatedPart(Result.PartName, 'themeOverride');
    if Part <> '' then
      Result.Theme.Read(FPackage.Root(Part));
    Map := MapIn(Result.Root);
    if Map = nil then
      Map := MapIn(Layout);
    if Map = nil then
      Map := NodeAt(Master, 'p:clrMap');
    Result.Theme.SetMap(Map);
    Place := Default(TReadPlace);
    Place.Part := Result.PartName;
    Place.HasLayers := (Layout <> nil) or (Master <> nil);
    Place.Usual := Result.Theme.ReadStyle(NodeAt(FPackage.Root(FPackage.MainName),
      'p:defaultTextStyle'), FPackage.MainName);
    if Layout <> nil then
      Place.Layout := ReadHolders(Result.Theme, Layout, Result.LayoutPart);
    if Master <> nil then
    begin
      Place.Master := ReadHolders(Result.Theme, Master, Result.MasterPart);
      Place.Title := StyleIn('p:titleStyle');
      Place.Body := StyleIn('p:bodyStyle');
      Place.Other := StyleIn('p:otherStyle');
    end;
    { The background comes from the first that has one. }
    for I := 0 to 2 do
    begin
      Layer := Result.Root;
      if I = 1 then
      begin
        Layer := Layout;
        Place.Part := Result.LayoutPart;
      end
      else if I = 2 then
      begin
        Layer := Master;
        Place.Part := Result.MasterPart;
      end;
      if Layer = nil then Continue;
      Reader := TSlideReader.Create(FPackage, Result.Theme, Place,
        FPackage.Root('ppt/tableStyles.xml'));
      try
        if I = 0 then
          Reader.ReadItems(Layer, Result.Items);
        if not Result.Back.IsGiven then
          Result.Back := Reader.ReadBackground(Layer);
      finally
        Reader.Free;
      end;
    end;
    Place.Part := Result.PartName;
    { White needs no fill, since that is what a slide is without one. }
    if not Result.Back.IsGiven and (Result.Theme.Scheme('bg1') <> NoColor) and
      (Result.Theme.Scheme('bg1') <> $FFFFFFFF) then
    begin
      Result.Back.Kind := fkSolid;
      Result.Back.Color := Result.Theme.Scheme('bg1');
    end;
    Result.HasOwnBack := NodeAt(Result.Root, 'p:cSld/p:bg') <> nil;
    Result.IsHidden := IsOff(Result.Root, 'show');
    for I := 0 to Result.Items.Count - 1 do
      SetNumber(Result.Items[I], Result.Number);
    ReadDecorations(Result, Layout, Master, Place);
  except
    Result.Free;
    raise;
  end;
end;

{ While something is changed, the page is the one from before the change. }
function TSlideDocument.GetPage(Index: Integer): TSlidePage;
begin
  while FPages.Count < FSlides.Count do
    FPages.Add(nil);
  Result := TSlidePage(FPages[Index]);
  if (Result <> nil) and (Result.PartName = FSlides[Index]) and (Result.Number = Index + 1) and
    ((FEditDepth > 0) or (Result.Root = FPackage.Root(FSlides[Index]))) then
    Exit;
  Result := ReadPage(Index);
  { The list frees the one that stood there. }
  FPages[Index] := Result;
end;

{ Steps }

function TSlideDocument.State: TState;
begin
  Result.Parts := Copy(FPackage.Parts);
  Result.Slide := FCurrent;
  Result.Selected := Copy(FSelected);
  Result.Anchor := FAnchor;
  Result.Caret := FCaret;
  Result.HasCaret := FHasCaret;
end;

procedure TSlideDocument.Announce;
begin
  if (FEditDepth = 0) and Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TSlideDocument.Refresh;
var
  I: Integer;
  Shared: TXmlNodes;
  Same: Boolean;
begin
  Inc(FVersion);
  ReadPresentation;
  FCurrent := EnsureRange(FCurrent, 0, Max(0, FSlides.Count - 1));
  { What slides take from other parts makes them old when it changes. }
  Shared := nil;
  for I := 0 to High(FPackage.Parts) do
    with FPackage.Parts[I] do
      if Changed and (FSlides.IndexOf(Name) < 0) then
        if Name = FPackage.MainName then
          AddNode(Shared, Root.Child('p:defaultTextStyle'))
        else
          AddNode(Shared, Root);
  Same := Length(Shared) = Length(FShared);
  if Same then
    for I := 0 to High(Shared) do
      Same := Same and (Shared[I] = FShared[I]);
  FShared := Shared;
  if not Same then
    FPages.Clear;
  while FPages.Count > FSlides.Count do
    FPages.Delete(FPages.Count - 1);
  { Old pages go, and those that were read in the middle of a change }
  for I := 0 to FPages.Count - 1 do
    if (FPages[I] <> nil) and ((TSlidePage(FPages[I]).PartName <> FSlides[I]) or
      (TSlidePage(FPages[I]).Root <> FPackage.Root(FSlides[I])) or
      (TSlidePage(FPages[I]).Root.Stamp = FStep)) then
      FPages[I] := nil;
end;

procedure TSlideDocument.Restore(const AState: TState);
begin
  FPackage.Parts := Copy(AState.Parts);
  Inc(FStep);
  FCurrent := AState.Slide;
  FSelected := Copy(AState.Selected);
  FAnchor := AState.Anchor;
  FCaret := AState.Caret;
  FHasCaret := AState.HasCaret;
  FPending := NoRunChange;
  FLastKind := ekOther;
  Refresh;
  Announce;
end;

procedure TSlideDocument.BeginEdit(Kind: TEditKind);
var
  Goes: Boolean;
begin
  { What is changed is looked up on the page as it is now. }
  if (FEditDepth = 0) and (FSlides.Count > 0) then
    GetPage(FCurrent);
  Inc(FEditDepth);
  if FEditDepth > 1 then Exit;
  Inc(FStep);
  FEditor.Step := FStep;
  FEditor.Number := FCurrent + 1;
  Goes := (Kind <> ekOther) and (Kind = FLastKind) and (FUndo <> nil);
  if Goes and (Kind <> ekNudge) then
    Goes := FHasCaret and not HasTextSelection and InSameText(FCaret, FLastPlace) and
      (ComparePlaces(FCaret, FLastPlace) = 0);
  FLastKind := Kind;
  if Goes then Exit;
  if Length(FUndo) >= UndoSteps then
    Delete(FUndo, 0, 1);
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)] := State;
end;

procedure TSlideDocument.EndEdit;
begin
  Dec(FEditDepth);
  if FEditDepth > 0 then Exit;
  FRedo := nil;
  FLastPlace := FCaret;
  Refresh;
  Announce;
end;

procedure TSlideDocument.BeginGroup;
begin
  if FEditDepth = 0 then
    FLastKind := ekOther;
  Inc(FGroupDepth);
  if FGroupDepth > 1 then Exit;
  FGroupUndo := Copy(FUndo);
  FGroupState := State;
  FGroupVersion := FVersion;
end;

procedure TSlideDocument.EndGroup;
begin
  Dec(FGroupDepth);
  if FGroupDepth > 0 then Exit;
  FLastKind := ekOther;
  FUndo := FGroupUndo;
  FGroupUndo := nil;
  if FVersion <> FGroupVersion then
  begin
    if Length(FUndo) >= UndoSteps then
      Delete(FUndo, 0, 1);
    SetLength(FUndo, Length(FUndo) + 1);
    FUndo[High(FUndo)] := FGroupState;
  end;
  FGroupState := Default(TState);
end;

procedure TSlideDocument.Undo;
var
  Last: TState;
begin
  if not CanUndo then Exit;
  SetLength(FRedo, Length(FRedo) + 1);
  FRedo[High(FRedo)] := State;
  Last := FUndo[High(FUndo)];
  SetLength(FUndo, Length(FUndo) - 1);
  Restore(Last);
end;

procedure TSlideDocument.Redo;
var
  Next: TState;
begin
  if not CanRedo then Exit;
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)] := State;
  Next := FRedo[High(FRedo)];
  SetLength(FRedo, Length(FRedo) - 1);
  Restore(Next);
end;

function TSlideDocument.CanUndo: Boolean;
begin
  Result := (FEditDepth = 0) and (FUndo <> nil);
end;

function TSlideDocument.CanRedo: Boolean;
begin
  Result := (FEditDepth = 0) and (FRedo <> nil);
end;

function TSlideDocument.Save: TBytes;
begin
  Result := FPackage.Save(Now);
end;

procedure TSlideDocument.MarkSaved;
begin
  FSaved := Copy(FPackage.Parts);
  FLastKind := ekOther;
end;

function TSlideDocument.GetModified: Boolean;
var
  I: Integer;
  Old: TWordPart;
begin
  Result := Length(FPackage.Parts) < Length(FSaved);
  for I := 0 to High(FPackage.Parts) do
    with FPackage.Parts[I] do
    begin
      if Result then Exit;
      Old := Default(TWordPart);
      if I <= High(FSaved) then
        Old := FSaved[I];
      { Parts are read when they are needed, so what did not change may have a root now. }
      Result := (Changed <> Old.Changed) or (Removed <> Old.Removed) or
        Changed and (Root <> Old.Root);
    end;
end;

{ Nodes }

function TSlideDocument.OwnRoot(const PartName: string): TXmlNode;
begin
  Result := FPackage.Root(PartName);
  if (Result = nil) or (Result.Stamp = FStep) then Exit;
  Result := FPool.Copy(Result);
  Result.Stamp := FStep;
  FPackage.SetRoot(PartName, Result);
end;

function TSlideDocument.OwnAt(const Path: TNodePath): TXmlNode;
var
  I: Integer;
begin
  Result := OwnRoot(FSlides[FCurrent]);
  for I := 0 to High(Path) do
    Result := FEditor.Own(Result, Path[I]);
end;

function TSlideDocument.OwnItem(const Path: TNodePath): TXmlNode;
var
  Item: TSlideItem;
  I, K: Integer;
begin
  Result := OwnAt(Path);
  if Result.Name <> 'mc:AlternateContent' then Exit;
  Item := GetPage(FCurrent).Find(Path);
  if (Item = nil) or (Item.Node = nil) or (Item.Outer = Item.Node) then Exit;
  { The branch with what is shown is found where it was read, since copies stand at the same
    place. }
  for I := 0 to High(Item.Outer.Items) do
    for K := 0 to High(Item.Outer.Items[I].Items) do
      if Item.Outer.Items[I].Items[K] = Item.Node then
        Exit(FEditor.Own(FEditor.Own(Result, I), K));
end;

function TSlideDocument.OwnLook(Node: TXmlNode): TXmlNode;
var
  Name: string;
  I: Integer;
begin
  Name := 'p:spPr';
  if Node.Name = 'p:grpSp' then
    Name := 'p:grpSpPr';
  Result := FEditor.Own(Node, Name);
  if Result <> nil then Exit;
  Result := FEditor.Make('<' + Name + '/>');
  I := 0;
  while (I < Length(Node.Items)) and ((Node.Items[I].Kind <> xnElement) or
    (Copy(Node.Items[I].Name, 1, 4) = 'p:nv') or (Node.Items[I].Name = 'p:blipFill')) do
    Inc(I);
  InsertNode(Node.Items, I, Result);
  Node.ItemsChanged := True;
end;

function TSlideDocument.OwnFrame(Node: TXmlNode; Old: TSlideItem): TXmlNode;
var
  Look: TXmlNode;
begin
  if Node.Name = 'p:graphicFrame' then
  begin
    Result := FEditor.Own(Node, 'p:xfrm');
    if Result = nil then
    begin
      Result := FEditor.Make('<p:xfrm/>');
      InsertNode(Node.Items, Node.IndexOf(Node.Child('p:nvGraphicFramePr')) + 1, Result);
      Node.ItemsChanged := True;
    end;
    Exit;
  end;
  Look := OwnLook(Node);
  Result := FEditor.Own(Look, 'a:xfrm');
  if Result <> nil then Exit;
  Result := FEditor.Make('<a:xfrm/>');
  { How the layout turned it stays true. }
  if (Old <> nil) and (Old.Rotation <> 0) then
    Result.SetAttribute('rot', Whole(Old.Rotation * 60000));
  PutChild(Look, Result, LookOrder);
end;

procedure TSlideDocument.OwnRows(const Path: TNodePath; out Table: TXmlNode;
  out Rows: TXmlNodes);
var
  I: Integer;
begin
  Rows := nil;
  Table := FEditor.Own(FEditor.Own(FEditor.Own(OwnItem(Path), 'a:graphic'), 'a:graphicData'),
    'a:tbl');
  for I := 0 to High(Table.Items) do
    if Table.Items[I].Name = 'a:tr' then
      AddNode(Rows, FEditor.Own(Table, I));
end;

function TSlideDocument.OwnCell(Row: TXmlNode; Index: Integer): TXmlNode;
begin
  Result := FEditor.Own(Row, NthChild(Row, 'a:tc', Index));
end;

function TSlideDocument.OwnBody(const Place: TTextPlace): TXmlNode;
var
  Table, Node: TXmlNode;
  Rows: TXmlNodes;
begin
  if Place.Row >= 0 then
  begin
    OwnRows(Place.Item, Table, Rows);
    Node := OwnCell(Rows[Place.Row], Place.Cell);
    Result := FEditor.Own(Node, 'a:txBody');
    if Result <> nil then Exit;
    Result := FEditor.Make('<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>');
    InsertNode(Node.Items, 0, Result);
  end
  else
  begin
    Node := OwnItem(Place.Item);
    Result := FEditor.Own(Node, 'p:txBody');
    if Result <> nil then Exit;
    { A shape without text gets a place for it, in front of its extensions. }
    Result := FEditor.Make('<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/>' +
      '<a:p><a:pPr algn="ctr"/></a:p></p:txBody>');
    if Node.Child('p:extLst') <> nil then
      InsertNode(Node.Items, Node.IndexOf(Node.Child('p:extLst')), Result)
    else
      AddNode(Node.Items, Result);
  end;
  Node.ItemsChanged := True;
end;

{ Selection }

procedure TSlideDocument.SetCurrent(Value: Integer);
begin
  Value := EnsureRange(Value, 0, Max(0, FSlides.Count - 1));
  if Value = FCurrent then Exit;
  FCurrent := Value;
  ClearSelection;
end;

function TSlideDocument.IsSelected(const Path: TNodePath): Boolean;
var
  I: Integer;
begin
  Result := False;
  for I := 0 to High(FSelected) do
    Result := Result or SamePath(FSelected[I], Path);
end;

procedure TSlideDocument.Select(const Path: TNodePath; Extend: Boolean);
var
  I: Integer;
begin
  FLastKind := ekOther;
  FHasCaret := False;
  if not Extend then
    FSelected := nil;
  for I := 0 to High(FSelected) do
    if SamePath(FSelected[I], Path) then
    begin
      Delete(FSelected, I, 1);
      Announce;
      Exit;
    end;
  SetLength(FSelected, Length(FSelected) + 1);
  FSelected[High(FSelected)] := Copy(Path);
  Announce;
end;

procedure TSlideDocument.SelectAll;
var
  I: Integer;
  Body: TSlideBody;
begin
  if FHasCaret then
  begin
    if not BodyAt(FCaret, Body) then Exit;
    SetCaret(TextPlace(FCaret.Item, 0, 0, FCaret.Row, FCaret.Cell));
    SetCaret(TextPlace(FCaret.Item, High(Body.Paragraphs), MaxInt, FCaret.Row, FCaret.Cell),
      True);
    Exit;
  end;
  FSelected := nil;
  if FSlides.Count > 0 then
    with GetPage(FCurrent) do
      for I := 0 to Items.Count - 1 do
        if Items[I].Kind <> ikHidden then
        begin
          SetLength(FSelected, Length(FSelected) + 1);
          FSelected[High(FSelected)] := Copy(Items[I].Path);
        end;
  Announce;
end;

procedure TSlideDocument.ClearSelection;
begin
  FSelected := nil;
  FHasCaret := False;
  FLastKind := ekOther;
  Announce;
end;

function TSlideDocument.SelectedItem: TSlideItem;
begin
  Result := nil;
  if (Length(FSelected) = 1) and (FSlides.Count > 0) then
    Result := GetPage(FCurrent).Find(FSelected[0]);
end;

function TSlideDocument.SelectedCells(out Row1, Cell1, Row2, Cell2: Integer): Boolean;
begin
  Result := FHasCaret and (FCaret.Row >= 0);
  Row1 := Min(FAnchor.Row, FCaret.Row);
  Row2 := Max(FAnchor.Row, FCaret.Row);
  Cell1 := Min(FAnchor.Cell, FCaret.Cell);
  Cell2 := Max(FAnchor.Cell, FCaret.Cell);
end;

{ The items that are selected. The caller frees the list. }
function TSlideDocument.FoundItems: TFPList;
var
  I: Integer;
  Item: TSlideItem;
begin
  Result := TFPList.Create;
  if FSlides.Count = 0 then Exit;
  for I := 0 to High(FSelected) do
  begin
    Item := GetPage(FCurrent).Find(FSelected[I]);
    if Item <> nil then
      Result.Add(Item);
  end;
end;

{ Text }

function TSlideDocument.BodyAt(const Place: TTextPlace; out Body: TSlideBody): Boolean;
var
  Item: TSlideItem;
begin
  Body := Default(TSlideBody);
  Result := False;
  if FSlides.Count = 0 then Exit;
  Item := GetPage(FCurrent).Find(Place.Item);
  if Item = nil then Exit;
  if Place.Row < 0 then
  begin
    Body := Item.Body;
    Exit((Item.Kind = ikShape) and not Item.IsConnector);
  end;
  if (Place.Row > High(Item.Rows)) or (Place.Cell > High(Item.Rows[Place.Row])) then Exit;
  Body := Item.Rows[Place.Row][Place.Cell].Body;
  Result := True;
end;

function TSlideDocument.ParagraphLength(const Place: TTextPlace): Integer;
var
  Body: TSlideBody;
begin
  Result := 0;
  if BodyAt(Place, Body) and (Place.Para <= High(Body.Paragraphs)) then
    Result := Length(TextOfParagraph(Body.Paragraphs[Place.Para]));
end;

procedure TSlideDocument.SetCaret(const Place: TTextPlace; Extend: Boolean);
var
  Body: TSlideBody;
  New: TTextPlace;
begin
  if not BodyAt(Place, Body) then Exit;
  New := Place;
  New.Item := Copy(Place.Item);
  New.Para := EnsureRange(New.Para, 0, Max(0, High(Body.Paragraphs)));
  New.Offset := EnsureRange(New.Offset, 0, ParagraphLength(New));
  FCaret := New;
  if not Extend or not FHasCaret or not SamePath(FAnchor.Item, New.Item) then
    FAnchor := New;
  FHasCaret := True;
  SetLength(FSelected, 1);
  FSelected[0] := Copy(New.Item);
  FPending := NoRunChange;
  if ComparePlaces(FCaret, FLastPlace) <> 0 then
    FLastKind := ekOther;
  Announce;
end;

procedure TSlideDocument.LeaveText;
begin
  FHasCaret := False;
  FLastKind := ekOther;
  Announce;
end;

function TSlideDocument.HasTextSelection: Boolean;
begin
  Result := FHasCaret and (ComparePlaces(FAnchor, FCaret) <> 0);
end;

procedure TSlideDocument.OrderedSelection(out First, Last: TTextPlace);
begin
  First := FAnchor;
  Last := FCaret;
  if ComparePlaces(First, Last) > 0 then
  begin
    First := FCaret;
    Last := FAnchor;
  end;
end;

function TSlideDocument.SelectedText: string;
var
  First, Last: TTextPlace;
  Body: TSlideBody;
  P, From, Upto, R, C, Row1, Row2, Cell1, Cell2: Integer;
  Text: string;
begin
  Result := '';
  if not HasTextSelection then Exit;
  if not InSameText(FAnchor, FCaret) then
  begin
    SelectedCells(Row1, Cell1, Row2, Cell2);
    for R := Row1 to Row2 do
    begin
      if R > Row1 then
        Result := Result + #10;
      for C := Cell1 to Cell2 do
      begin
        if C > Cell1 then
          Result := Result + #9;
        if BodyAt(TextPlace(FCaret.Item, 0, 0, R, C), Body) then
          Result := Result + StringReplace(Body.Text, #10, ' ', [rfReplaceAll]);
      end;
    end;
    Exit;
  end;
  OrderedSelection(First, Last);
  if not BodyAt(First, Body) then Exit;
  for P := First.Para to Min(Last.Para, High(Body.Paragraphs)) do
  begin
    Text := TextOfParagraph(Body.Paragraphs[P]);
    From := 0;
    if P = First.Para then
      From := First.Offset
    else
      Result := Result + #10;
    Upto := Length(Text);
    if P = Last.Para then
      Upto := Last.Offset;
    Result := Result + Copy(Text, From + 1, Upto - From);
  end;
end;

{ 0 for blanks, 1 for letters and digits, 2 for the rest }
function LetterKind(Code: LongWord): Integer;
begin
  if (Code <= $20) or (Code = $A0) or (Code = $3000) then
    Result := 0
  else if (Code < $80) and not (Chr(Code) in ['0'..'9', 'A'..'Z', 'a'..'z', '_']) or
    (Code >= $2010) and (Code <= $206F) or (Code >= $3001) and (Code <= $301F) or
    (Code >= $FF00) and (Code <= $FF0F) then
    Result := 2
  else
    Result := 1;
end;

function TSlideDocument.MoveCaret(const From: TTextPlace; Forward, ByWord: Boolean): TTextPlace;
var
  Body: TSlideBody;
  Text: string;
  At, Next, Kind: Integer;

  function KindAt(Position: Integer): Integer;
  begin
    Result := LetterKind(CodePointAt(Text, Position + 1));
  end;

  { Letters with all that belongs to them are found from the start. }
  function Before(Position: Integer): Integer;
  var
    Scan: Integer;
  begin
    Before := 0;
    Scan := 0;
    while Scan < Position do
    begin
      Before := Scan;
      Inc(Scan, ClusterLength(Text, Scan + 1));
    end;
  end;

begin
  Result := From;
  if not BodyAt(From, Body) or (From.Para > High(Body.Paragraphs)) then Exit;
  Text := TextOfParagraph(Body.Paragraphs[From.Para]);
  At := From.Offset;
  if Forward then
  begin
    if At >= Length(Text) then
    begin
      if From.Para < High(Body.Paragraphs) then
      begin
        Inc(Result.Para);
        Result.Offset := 0;
      end;
      Exit;
    end;
    Kind := KindAt(At);
    Inc(At, ClusterLength(Text, At + 1));
    if ByWord then
    begin
      while (At < Length(Text)) and (KindAt(At) = Kind) do
        Inc(At, ClusterLength(Text, At + 1));
      while (At < Length(Text)) and (KindAt(At) = 0) do
        Inc(At, ClusterLength(Text, At + 1));
    end;
    Result.Offset := At;
    Exit;
  end;
  if At = 0 then
  begin
    if From.Para > 0 then
    begin
      Dec(Result.Para);
      Result.Offset := Length(TextOfParagraph(Body.Paragraphs[Result.Para]));
    end;
    Exit;
  end;
  At := Before(At);
  if ByWord then
  begin
    while (At > 0) and (KindAt(At) = 0) do
      At := Before(At);
    Kind := KindAt(At);
    while At > 0 do
    begin
      Next := Before(At);
      if KindAt(Next) <> Kind then Break;
      At := Next;
    end;
  end;
  Result.Offset := At;
end;

{ A box that grows with its text }
procedure TSlideDocument.FitText(const Place: TTextPlace);
var
  Page: TSlidePage;
  Item: TSlideItem;
  Layout: TTextLayout;
  Need: Double;
begin
  if (FMetrics = nil) or (Place.Row >= 0) then Exit;
  Page := ReadPage(FCurrent);
  try
    Item := Page.Find(Place.Item);
    if (Item = nil) or (Item.Body.Autofit <> 'resize') or (Item.Body.Vertical <> '') or
      not Item.HasFrame then
      Exit;
    Layout := LayoutBody(Item.Body, EmuToPixels(Item.Width), EmuToPixels(Item.Height), FMetrics,
      Default(TLayoutOptions));
    Need := (Layout.ContentHeight + Layout.Insets.Top + Layout.Insets.Bottom) * EmuPerPixel;
    if Abs(Need - Item.Height) >= EmuPerPixel / 2 then
      SetFrameOf(Place.Item, Item.X, Item.Y, Item.Width, Need);
  finally
    Page.Free;
  end;
end;

procedure TSlideDocument.EraseSelected;
var
  First, Last, Place: TTextPlace;
  Body: TSlideBody;
  R, C, Row1, Row2, Cell1, Cell2: Integer;
begin
  if not HasTextSelection then Exit;
  if InSameText(FAnchor, FCaret) then
  begin
    OrderedSelection(First, Last);
    FEditor.Erase(OwnBody(First), First.Para, First.Offset, Last.Para, Last.Offset);
  end
  else
  begin
    SelectedCells(Row1, Cell1, Row2, Cell2);
    for R := Row1 to Row2 do
      for C := Cell1 to Cell2 do
      begin
        Place := TextPlace(FCaret.Item, 0, 0, R, C);
        if BodyAt(Place, Body) then
          FEditor.Clear(OwnBody(Place));
      end;
    First := TextPlace(FCaret.Item, 0, 0, Row1, Cell1);
  end;
  FCaret := First;
  FAnchor := First;
end;

procedure TSlideDocument.TypeText(const Text: string; Kind: TEditKind);
var
  Body: TSlideBody;
  Node: TXmlNode;
  I, Start: Integer;
  Clean, Piece: string;
begin
  if not FHasCaret or not BodyAt(FCaret, Body) then Exit;
  { Without the signs that no XML may hold }
  Clean := '';
  for I := 1 to Length(Text) do
    if Text[I] in [#9, #10, #11, #32..#255] then
      Clean := Clean + Text[I];
  if (Clean = '') and not HasTextSelection then Exit;
  BeginEdit(Kind);
  try
    EraseSelected;
    Node := OwnBody(FCaret);
    if CountOf(Node, 'a:p') = 0 then
      FEditor.Clear(Node);
    Start := 1;
    for I := 1 to Length(Clean) + 1 do
      if (I > Length(Clean)) or (Clean[I] in [#10, #11]) then
      begin
        Piece := Copy(Clean, Start, I - Start);
        Start := I + 1;
        if Piece <> '' then
        begin
          FEditor.PutText(FEditor.Para(Node, FCaret.Para), FCaret.Offset, Piece, FPending);
          Inc(FCaret.Offset, Length(Piece));
          FPending := NoRunChange;
        end;
        if I > Length(Clean) then Break;
        if Clean[I] = #11 then
        begin
          FEditor.PutBreak(FEditor.Para(Node, FCaret.Para), FCaret.Offset);
          Inc(FCaret.Offset);
        end
        else
        begin
          FEditor.PutParagraph(Node, FCaret.Para, FCaret.Offset);
          Inc(FCaret.Para);
          FCaret.Offset := 0;
        end;
      end;
    FAnchor := FCaret;
    FitText(FCaret);
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.Erase(Forward, ByWord: Boolean);
var
  Place: TTextPlace;
  Body: TSlideBody;
  Change: TParaChange;
  Kind: TEditKind;
begin
  if not FHasCaret or not BodyAt(FCaret, Body) then Exit;
  Kind := ekOther;
  Place := FAnchor;
  if not HasTextSelection then
  begin
    { At the start of a paragraph its sign goes first. }
    if not Forward and (FCaret.Offset = 0) and (FCaret.Para <= High(Body.Paragraphs)) and
      (Body.Paragraphs[FCaret.Para].Look.Bullet.Kind > bkNone) then
    begin
      Change := NoParaChange;
      Change.Bullet := bkNone;
      FormatParagraphs(Change);
      Exit;
    end;
    Place := MoveCaret(FCaret, Forward, ByWord);
    if ComparePlaces(Place, FCaret) = 0 then Exit;
    Kind := ekErase;
  end;
  BeginEdit(Kind);
  try
    FAnchor := Place;
    EraseSelected;
    FitText(FCaret);
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.EachText(Method: TTextMethod);
var
  First, Last: TTextPlace;
  Body: TSlideBody;
  Items: TFPList;
  I, R, C, Row1, Row2, Cell1, Cell2: Integer;

  procedure All(const Path: TNodePath; Row, Cell: Integer);
  begin
    Method(TextPlace(Path, 0, 0, Row, Cell), TextPlace(Path, MaxInt, MaxInt, Row, Cell));
  end;

  procedure AllOf(Item: TSlideItem);
  var
    K, L: Integer;
  begin
    if (Item.Kind = ikShape) and (Item.Body.Node <> nil) then
      All(Item.Path, -1, -1);
    for K := 0 to Item.Count - 1 do
      AllOf(Item[K]);
    if Item.Kind = ikTable then
      for K := 0 to High(Item.Rows) do
        for L := 0 to High(Item.Rows[K]) do
          All(Item.Path, K, L);
  end;

begin
  if not FHasCaret then
  begin
    Items := FoundItems;
    try
      for I := 0 to Items.Count - 1 do
        AllOf(TSlideItem(Items[I]));
    finally
      Items.Free;
    end;
  end
  else if InSameText(FAnchor, FCaret) then
  begin
    OrderedSelection(First, Last);
    if BodyAt(First, Body) then
      Method(First, Last);
  end
  else
  begin
    SelectedCells(Row1, Cell1, Row2, Cell2);
    for R := Row1 to Row2 do
      for C := Cell1 to Cell2 do
        if BodyAt(TextPlace(FCaret.Item, 0, 0, R, C), Body) then
          All(FCaret.Item, R, C);
  end;
end;

procedure TSlideDocument.ChangeRunsAt(const First, Last: TTextPlace);
var
  Body: TSlideBody;
begin
  BodyAt(First, Body);
  FEditor.ChangeRuns(OwnBody(First), First.Para, First.Offset, Last.Para, Last.Offset, FRunChange,
    Body);
  FitText(First);
end;

procedure TSlideDocument.ChangeParasAt(const First, Last: TTextPlace);
var
  Body: TSlideBody;
begin
  BodyAt(First, Body);
  FEditor.ChangeParas(OwnBody(First), First.Para, Last.Para, FParaChange, Body);
  FitText(First);
end;

procedure TSlideDocument.FormatText(const Change: TRunChange);
begin
  if (FSelected = nil) or Change.IsEmpty then Exit;
  if FHasCaret and not HasTextSelection and (ParagraphLength(FCaret) > 0) then
  begin
    { It counts for the letters that are typed next. }
    FPending.Add(Change);
    Announce;
    Exit;
  end;
  BeginEdit;
  try
    FRunChange := Change;
    EachText(@ChangeRunsAt);
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.FormatParagraphs(const Change: TParaChange);
begin
  if FSelected = nil then Exit;
  BeginEdit;
  try
    FParaChange := Change;
    EachText(@ChangeParasAt);
  finally
    EndEdit;
  end;
end;

{ Changes the fill or the anchor of the selected cells, or of all }
procedure TSlideDocument.ChangeCells(const Path: TNodePath; Node: TXmlNode;
  const Anchor: string);
var
  R, C, Row1, Row2, Cell1, Cell2: Integer;
  Table, Look: TXmlNode;
  Rows: TXmlNodes;
begin
  OwnRows(Path, Table, Rows);
  if not SelectedCells(Row1, Cell1, Row2, Cell2) then
  begin
    Row1 := 0;
    Cell1 := 0;
    Row2 := MaxInt;
    Cell2 := MaxInt;
  end;
  for R := Row1 to Min(Row2, High(Rows)) do
    for C := Cell1 to Min(Cell2, CountOf(Rows[R], 'a:tc') - 1) do
    begin
      Look := FEditor.Need(OwnCell(Rows[R], C), 'a:tcPr');
      if Anchor <> '' then
        Look.SetAttribute('anchor', Anchor);
      if Node <> nil then
      begin
        DropChildren(Look, FillNames);
        PutChild(Look, FEditor.CopyAll(Node), CellOrder);
      end;
    end;
end;

procedure TSlideDocument.SetTextAnchor(const Anchor: string);
var
  Items: TFPList;
  I: Integer;
  Item: TSlideItem;
begin
  Items := FoundItems;
  BeginEdit;
  try
    for I := 0 to Items.Count - 1 do
    begin
      Item := TSlideItem(Items[I]);
      if (Item.Kind = ikShape) and (Item.Body.Node <> nil) then
        FEditor.Need(OwnBody(TextPlace(Item.Path, 0, 0)), 'a:bodyPr').SetAttribute('anchor',
          Anchor)
      else if Item.Kind = ikTable then
        ChangeCells(Item.Path, nil, Anchor);
    end;
  finally
    EndEdit;
    Items.Free;
  end;
end;

{ Every text below an item, in the order of the file }
procedure CollectTexts(Item: TSlideItem; var List: TTextPlaces);
var
  I, K: Integer;

  procedure Add(const Place: TTextPlace);
  begin
    SetLength(List, Length(List) + 1);
    List[High(List)] := Place;
  end;

begin
  if (Item.Kind = ikShape) and (Item.Body.Node <> nil) then
    Add(TextPlace(Item.Path, 0, 0));
  for I := 0 to Item.Count - 1 do
    CollectTexts(Item[I], List);
  if Item.Kind = ikTable then
    for I := 0 to High(Item.Rows) do
      for K := 0 to High(Item.Rows[I]) do
        if Item.Rows[I][K].Body.Node <> nil then
          Add(TextPlace(Item.Path, 0, 0, I, K));
end;

function TextsOf(Page: TSlidePage): TTextPlaces;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to Page.Items.Count - 1 do
    CollectTexts(Page.Items[I], Result);
end;

function TSlideDocument.LookOf(out Run: TSlideRun; out Para: TSlideParagraph;
  out Anchor: string): Boolean;
var
  First, Last: TTextPlace;
  Texts: TTextPlaces;
  Body: TSlideBody;
  Item: TSlideItem;
  R, At: Integer;
begin
  Run := Default(TSlideRun);
  Para := Default(TSlideParagraph);
  Anchor := '';
  Result := False;
  if FHasCaret then
    OrderedSelection(First, Last)
  else
  begin
    if FSelected = nil then Exit;
    Item := GetPage(FCurrent).Find(FSelected[0]);
    if Item = nil then Exit;
    Texts := nil;
    CollectTexts(Item, Texts);
    if Texts = nil then Exit;
    First := Texts[0];
  end;
  if not BodyAt(First, Body) then Exit;
  Result := True;
  Anchor := Body.Anchor;
  if First.Para > High(Body.Paragraphs) then Exit;
  Para := Body.Paragraphs[First.Para];
  Run.Size := Para.Look.Size;
  Run.Color := Para.Look.Color;
  Run.Bold := Para.Look.Bold = tsYes;
  Run.Italic := Para.Look.Italic = tsYes;
  Run.Font := Para.Look.Latin;
  At := 0;
  for R := 0 to High(Para.Runs) do
  begin
    { At an edge a selection goes by what follows, and a caret by what comes before. }
    if (R = 0) or (At < First.Offset) or HasTextSelection and (At = First.Offset) then
      if Para.Runs[R].Text <> #10 then
        Run := Para.Runs[R];
    Inc(At, Length(Para.Runs[R].Text));
  end;
  if not FHasCaret or FPending.IsEmpty then Exit;
  if FPending.Switches[rsBold] <> tsUnset then
    Run.Bold := FPending.Switches[rsBold] = tsYes;
  if FPending.Switches[rsItalic] <> tsUnset then
    Run.Italic := FPending.Switches[rsItalic] = tsYes;
  if FPending.Switches[rsUnderline] <> tsUnset then
    Run.Underline := Copy('sng', 1, 3 * Ord(FPending.Switches[rsUnderline] = tsYes));
  if FPending.Switches[rsStrike] <> tsUnset then
    Run.Strike := Copy('sngStrike', 1, 9 * Ord(FPending.Switches[rsStrike] = tsYes));
  if FPending.Size > 0 then
    Run.Size := FPending.Size;
  if FPending.Color <> NoColor then
    Run.Color := FPending.Color;
  if FPending.Font <> '' then
    Run.Font := FPending.Font;
end;

function FoldCase(const Text: string): string;
begin
  Result := UTF8Encode(UnicodeLowerCase(UTF8Decode(Text)));
  { Letters that change their length would move everything behind them. }
  if Length(Result) <> Length(Text) then
    Result := LowerCase(Text);
end;

{ From the end of the text, up to a place where it begins. 0 when there is none. }
function LastPos(const Wanted, Text: string; Before: Integer): Integer;
begin
  for Result := Min(Before - 1, Length(Text) - Length(Wanted) + 1) downto 1 do
    if CompareByte(Text[Result], Wanted[1], Length(Wanted)) = 0 then Exit;
  Result := 0;
end;

function TSlideDocument.FindText(const Text: string; Forward: Boolean): Boolean;
var
  Texts: TTextPlaces;
  Body: TSlideBody;
  Wanted: string;
  Turn, Slide, Old, I, At, Para, Found, Start: Integer;
  First, Last: TTextPlace;

  { From a place on in one text }
  function Search: Boolean;
  var
    Line: string;
  begin
    Search := False;
    if not BodyAt(Texts[I], Body) then Exit;
    if Para < 0 then
      Para := High(Body.Paragraphs);
    while (Para >= 0) and (Para <= High(Body.Paragraphs)) do
    begin
      Line := FoldCase(TextOfParagraph(Body.Paragraphs[Para]));
      if Forward then
        Found := Pos(Wanted, Line, At + 1)
      else
        Found := LastPos(Wanted, Line, At);
      if Found > 0 then
        Exit(True);
      if Forward then
      begin
        Inc(Para);
        At := 0;
      end
      else
      begin
        Dec(Para);
        At := MaxInt;
        if Para < 0 then Exit;
      end;
    end;
  end;

begin
  Result := False;
  Wanted := FoldCase(Text);
  if (Wanted = '') or (FSlides.Count = 0) then Exit;
  Old := FCurrent;
  Slide := FCurrent;
  { The current slide comes again at the end, for what stands before the caret. }
  for Turn := 0 to FSlides.Count do
  begin
    FCurrent := Slide;
    Texts := TextsOf(GetPage(Slide));
    Start := -1;
    if (Turn = 0) and FHasCaret then
      for I := 0 to High(Texts) do
        if InSameText(Texts[I], FCaret) then
          Start := I;
    if Start >= 0 then
      I := Start
    else if Forward then
      I := 0
    else
      I := High(Texts);
    while (I >= 0) and (I <= High(Texts)) and not Result do
    begin
      if I = Start then
      begin
        OrderedSelection(First, Last);
        if Forward then
        begin
          Para := Last.Para;
          At := Last.Offset;
        end
        else
        begin
          Para := First.Para;
          At := First.Offset + 1;
        end;
      end
      else if Forward then
      begin
        Para := 0;
        At := 0;
      end
      else
      begin
        Para := -1;
        At := MaxInt;
      end;
      Result := Search;
      if not Result then
        if Forward then
          Inc(I)
        else
          Dec(I);
    end;
    if Result then
    begin
      First := Texts[I];
      SetCaret(TextPlace(First.Item, Para, Found - 1, First.Row, First.Cell));
      SetCaret(TextPlace(First.Item, Para, Found - 1 + Length(Wanted), First.Row, First.Cell),
        True);
      Exit;
    end;
    if Forward then
      Slide := (Slide + 1) mod FSlides.Count
    else
      Slide := (Slide + FSlides.Count - 1) mod FSlides.Count;
  end;
  FCurrent := Old;
end;

function TSlideDocument.ReplaceAll(const Text, NewText: string): Integer;
var
  Texts: TTextPlaces;
  Body: TSlideBody;
  Slide, I, P, At, Before, Old: Integer;
  Wanted, Line: string;
  Para: TXmlNode;
begin
  Result := 0;
  Wanted := FoldCase(Text);
  if Wanted = '' then Exit;
  Old := FCurrent;
  BeginEdit;
  try
    for Slide := 0 to FSlides.Count - 1 do
    begin
      FCurrent := Slide;
      FEditor.Number := Slide + 1;
      Texts := TextsOf(GetPage(Slide));
      for I := 0 to High(Texts) do
      begin
        if not BodyAt(Texts[I], Body) then Continue;
        Before := Result;
        for P := 0 to High(Body.Paragraphs) do
        begin
          Line := FoldCase(TextOfParagraph(Body.Paragraphs[P]));
          { From the end on, so that the places of the others stay }
          At := MaxInt;
          repeat
            At := LastPos(Wanted, Line, At);
            if At = 0 then Break;
            Para := FEditor.Para(OwnBody(Texts[I]), P);
            if FEditor.Replace(Para, At - 1, Length(Wanted), NewText) then
              Inc(Result);
            At := At - Length(Wanted) + 1;
          until At <= 0;
        end;
        if Result > Before then
          FitText(Texts[I]);
      end;
    end;
    FCurrent := Old;
    if Result > 0 then
      FHasCaret := False;
  finally
    EndEdit;
  end;
end;

{ Items }

function TSlideDocument.TreePath: TNodePath;
var
  Root, Data: TXmlNode;
begin
  Root := FPackage.Root(FSlides[FCurrent]);
  Data := Root.Child('p:cSld');
  Result := PathWith(PathWith(nil, Root.IndexOf(Data)), Data.IndexOf(Data.Child('p:spTree')));
end;

function TSlideDocument.NextShapeId: Integer;
var
  Largest: Integer;

  procedure Scan(Node: TXmlNode);
  var
    Item: TXmlNode;
  begin
    if Node.Name = 'p:cNvPr' then
      Largest := Max(Largest, Round(EnsureRange(EmuOf(Node, 'id', 0), 0, MaxInt - 1)));
    for Item in Node.Items do
      if Item.Kind = xnElement then
        Scan(Item);
  end;

begin
  Largest := 1;
  Scan(FPackage.Root(FSlides[FCurrent]));
  Result := Largest + 1;
end;

{ Behind the last item, before the extensions of the tree }
function TSlideDocument.AddItem(Node: TXmlNode): TNodePath;
var
  Tree: TXmlNode;
  I: Integer;
begin
  Result := TreePath;
  Tree := OwnAt(Result);
  I := Length(Tree.Items);
  while (I > 0) and ((Tree.Items[I - 1].Kind <> xnElement) or
    (Tree.Items[I - 1].Name = 'p:extLst')) do
    Dec(I);
  InsertNode(Tree.Items, I, Node);
  Tree.ItemsChanged := True;
  Result := PathWith(Result, I);
end;

procedure TSlideDocument.SelectNew(const Path: TNodePath);
begin
  SetLength(FSelected, 1);
  FSelected[0] := Path;
  FHasCaret := False;
  FPending := NoRunChange;
end;

procedure TSlideDocument.AddShape(const Preset: string; X, Y, W, H: Double; FlipH,
  FlipV: Boolean);
const
  Arrow = ' type="triangle" w="med" len="med"/>';
var
  Id, Ends, Kind, Frame, Xml: string;
begin
  if FSlides.Count = 0 then Exit;
  BeginEdit;
  try
    Id := IntToStr(NextShapeId);
    Ends := '';
    Kind := Preset;
    if (Preset = 'lineArrow') or (Preset = 'lineArrowDouble') then
    begin
      Kind := 'straightConnector1';
      if Preset = 'lineArrowDouble' then
        Ends := '<a:headEnd' + Arrow;
      Ends := Ends + '<a:tailEnd' + Arrow;
    end;
    Frame := '<p:spPr>' + FrameXml('a:xfrm', X, Y, W, H, FlipH, FlipV) + '<a:prstGeom prst="' +
      Kind + '"><a:avLst/></a:prstGeom>';
    if IsConnectorPreset(Kind) then
      Xml := '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="' + Id + '" name="Connector ' + Id +
        '"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>' + Frame + '<a:ln w="19050" cap="flat">' +
        '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>' + Ends +
        '</a:ln></p:spPr></p:cxnSp>'
    else
      Xml := '<p:sp><p:nvSpPr><p:cNvPr id="' + Id + '" name="Shape ' + Id +
        '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' + Frame +
        '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill></p:spPr>' +
        '<p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="ctr"/><a:lstStyle/>' +
        '<a:p><a:pPr algn="ctr"/><a:endParaRPr lang="ko-KR"><a:solidFill>' +
        '<a:schemeClr val="bg1"/></a:solidFill></a:endParaRPr></a:p></p:txBody></p:sp>';
    SelectNew(AddItem(FEditor.Make(Xml)));
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.AddTextBox(X, Y, W, H: Double);
var
  Id: string;
begin
  if FSlides.Count = 0 then Exit;
  BeginEdit;
  try
    Id := IntToStr(NextShapeId);
    SelectNew(AddItem(FEditor.Make('<p:sp><p:nvSpPr><p:cNvPr id="' + Id + '" name="TextBox ' +
      Id + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>' +
      FrameXml('a:xfrm', X, Y, W, H) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/>' +
      '</a:bodyPr><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>')));
    FCaret := TextPlace(FSelected[0], 0, 0);
    FAnchor := FCaret;
    FHasCaret := True;
    FitText(FCaret);
  finally
    EndEdit;
  end;
end;

function TSlideDocument.AddPicture(const Extension: string; const Data: TBytes; X, Y, W,
  H: Double): Boolean;
var
  Id, Relation, Kind: string;
begin
  Kind := LowerCase(Extension);
  case Kind of
    'png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff', 'svg':
      Result := FSlides.Count > 0;
  else
    Result := False;
  end;
  if not Result then Exit;
  BeginEdit;
  try
    Relation := FPackage.AddRelation(FSlides[FCurrent], 'image', FPackage.AddMedia(Kind, Data));
    Id := IntToStr(NextShapeId);
    SelectNew(AddItem(FEditor.Make('<p:pic><p:nvPicPr><p:cNvPr id="' + Id + '" name="Picture ' +
      Id + '"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="' + Relation + '"/><a:stretch><a:fillRect/></a:stretch>' +
      '</p:blipFill><p:spPr>' + FrameXml('a:xfrm', X, Y, W, H) +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')));
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.AddTable(Rows, Cols: Integer; X, Y, W, H: Double);
var
  Xml, Id, Line: string;
  I: Integer;
begin
  if FSlides.Count = 0 then Exit;
  Rows := EnsureRange(Rows, 1, 75);
  Cols := EnsureRange(Cols, 1, 75);
  BeginEdit;
  try
    Id := IntToStr(NextShapeId);
    Xml := '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + Id + '" name="Table ' + Id +
      '"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>' +
      '<p:nvPr/></p:nvGraphicFramePr>' + FrameXml('p:xfrm', X, Y, W, H) +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
      '<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>' + DefaultTableStyle +
      '</a:tableStyleId></a:tblPr><a:tblGrid>';
    Line := '<a:tr h="' + Whole(H / Rows) + '">';
    for I := 1 to Cols do
    begin
      Xml := Xml + '<a:gridCol w="' + Whole(W / Cols) + '"/>';
      Line := Line + '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>';
    end;
    Xml := Xml + '</a:tblGrid>';
    for I := 1 to Rows do
      Xml := Xml + Line + '</a:tr>';
    SelectNew(AddItem(FEditor.Make(Xml +
      '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')));
    FCaret := TextPlace(FSelected[0], 0, 0, 0, 0);
    FAnchor := FCaret;
    FHasCaret := True;
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.DeleteSelected;
var
  Paths: TNodePaths;
  I, K: Integer;
  Path: TNodePath;
  Parent: TXmlNode;
  Names: TStringArray;
  HasMore: Boolean;

  procedure Collect(Item: TSlideItem);
  var
    N: Integer;
  begin
    if Item = nil then Exit;
    if Item.Media <> '' then
      Insert(Item.Media, Names, Length(Names));
    if Item.ChartPart <> '' then
      Insert(Item.ChartPart, Names, Length(Names));
    for N := 0 to Item.Count - 1 do
      Collect(Item[N]);
  end;

begin
  if FSelected = nil then Exit;
  Names := nil;
  Paths := SortedPaths(FSelected);
  BeginEdit;
  try
    { From the end on, so that the places of the others stay }
    for I := High(Paths) downto 0 do
    begin
      Path := Paths[I];
      Collect(GetPage(FCurrent).Find(Path));
      repeat
        Parent := OwnAt(ParentPath(Path));
        RemoveNodes(Parent.Items, Path[High(Path)], 1);
        Parent.ItemsChanged := True;
        { A group without anything in it goes too. }
        HasMore := Parent.Name <> 'p:grpSp';
        for K := 0 to High(Parent.Items) do
          HasMore := HasMore or IsItemName(Parent.Items[K].Name);
        Path := ParentPath(Path);
      until HasMore;
    end;
    FSelected := nil;
    FHasCaret := False;
    RemoveUnused(Names);
  finally
    EndEdit;
  end;
end;

{ An attribute such as r:embed or r:id has this value. }
function UsesRelation(Node: TXmlNode; const Id: string): Boolean;
var
  I: Integer;
begin
  Result := False;
  for I := 0 to High(Node.Attributes) do
    if (Copy(Node.Attributes[I].Name, 1, 2) = 'r:') and (Node.Attributes[I].Value = Id) then
      Exit(True);
  for I := 0 to High(Node.Items) do
    if (Node.Items[I].Kind = xnElement) and UsesRelation(Node.Items[I], Id) then
      Exit(True);
end;

{ Takes out the parts that nothing leads to anymore, with what only they led to }
procedure TSlideDocument.RemoveUnused(const Names: array of string);
var
  Name, Owner: string;
  Relation: TWordRelation;
  Used: Boolean;
  Below: TStringArray;
  I: Integer;
begin
  for Name in Names do
  begin
    if (Name = '') or not FPackage.Has(Name) then Continue;
    { The slide lets go of it first. }
    Owner := FSlides[FCurrent];
    if FPackage.Has(Owner) then
      for Relation in FPackage.RelationsFrom(Owner) do
        if not Relation.External and (FPackage.Target(Owner, Relation.Id) = Name) and
          not UsesRelation(FPackage.Root(Owner), Relation.Id) then
          FPackage.RemoveRelation(Owner, Relation.Id);
    Used := False;
    for I := 0 to High(FPackage.Parts) do
    begin
      Owner := FPackage.Parts[I].Name;
      if Used then Break;
      if FPackage.Parts[I].Removed or (ExtractFileExt(Owner) <> '.rels') then Continue;
      Owner := StringReplace(Copy(Owner, 1, Length(Owner) - 5), '_rels/', '', []);
      for Relation in FPackage.RelationsFrom(Owner) do
        if not Relation.External and (FPackage.Target(Owner, Relation.Id) = Name) then
          Used := True;
    end;
    if Used then Continue;
    Below := nil;
    for Relation in FPackage.RelationsFrom(Name) do
      if not Relation.External then
        Insert(FPackage.Target(Name, Relation.Id), Below, Length(Below));
    FPackage.RemovePart(Name);
    RemoveUnused(Below);
  end;
end;

{ The columns and rows of a table go with its frame. }
procedure TSlideDocument.FitTable(Old: TSlideItem; W, H: Double);
var
  Table, Grid: TXmlNode;
  Rows, Cols: TXmlNodes;
  I: Integer;

  procedure Spread(const Nodes: TXmlNodes; const Name: string; const Sizes: TDoubles;
    Total: Double);
  var
    K: Integer;
    Sum, Given, Value: Double;
  begin
    Sum := 0;
    for K := 0 to High(Sizes) do
      Sum := Sum + Sizes[K];
    Given := 0;
    if Sum > 0 then
      for K := 0 to Min(High(Sizes), High(Nodes)) do
      begin
        Value := Max(1, Round(Sizes[K] * Total / Sum));
        { What rounding left over goes to the last one. }
        if K = High(Nodes) then
          Value := Max(1, Round(Total) - Given);
        Given := Given + Value;
        Nodes[K].SetAttribute(Name, Whole(Value));
      end;
  end;

begin
  OwnRows(Old.Path, Table, Rows);
  if Abs(Old.Width - W) > 0.5 then
  begin
    Grid := FEditor.Own(Table, 'a:tblGrid');
    Cols := nil;
    if Grid <> nil then
      for I := 0 to High(Grid.Items) do
        if Grid.Items[I].Name = 'a:gridCol' then
          AddNode(Cols, FEditor.Own(Grid, I));
    Spread(Cols, 'w', Old.ColumnWidths, W);
  end;
  if Abs(Old.Height - H) > 0.5 then
    Spread(Rows, 'h', Old.RowHeights, H);
end;

procedure TSlideDocument.SetFrameOf(const Path: TNodePath; X, Y, W, H: Double;
  KeepSize: Boolean);
var
  Old: TSlideItem;
  Frame, Node: TXmlNode;
begin
  Old := GetPage(FCurrent).Find(Path);
  Frame := OwnFrame(OwnItem(Path), Old);
  Node := FEditor.Own(Frame, 'a:off');
  if Node = nil then
  begin
    Node := FEditor.Make('<a:off/>');
    InsertNode(Frame.Items, 0, Node);
    Frame.ItemsChanged := True;
  end;
  SetValue(Node, 'x', Whole(X));
  SetValue(Node, 'y', Whole(Y));
  Node := FEditor.Own(Frame, 'a:ext');
  if Node = nil then
  begin
    Node := FEditor.Make('<a:ext/>');
    InsertNode(Frame.Items, Frame.IndexOf(Frame.Child('a:off')) + 1, Node);
    Frame.ItemsChanged := True;
  end
  else if KeepSize then
    Exit;
  SetValue(Node, 'cx', Whole(Max(W, 0)));
  SetValue(Node, 'cy', Whole(Max(H, 0)));
  if (Old <> nil) and (Old.Kind = ikTable) then
    FitTable(Old, W, H);
end;

procedure TSlideDocument.SetFrame(const Path: TNodePath; X, Y, W, H, Rotation: Double; FlipH,
  FlipV: Boolean);
var
  Frame, Node: TXmlNode;

  procedure Flag(const Name: string; Value: Boolean);
  begin
    if Value then
      SetValue(Frame, Name, '1')
    else
      Frame.RemoveAttribute(Name);
  end;

begin
  BeginEdit;
  try
    SetFrameOf(Path, X, Y, W, H);
    Node := OwnItem(Path);
    if Node.Name <> 'p:graphicFrame' then
    begin
      Frame := OwnFrame(Node, nil);
      Rotation := Rotation - 360 * Floor(Rotation / 360);
      if Round(Rotation * 60000) mod 21600000 = 0 then
        Frame.RemoveAttribute('rot')
      else
        SetValue(Frame, 'rot', Whole(Rotation * 60000));
      Flag('flipH', FlipH);
      Flag('flipV', FlipV);
    end;
    if FEditDepth = 1 then
      FollowConnectors;
  finally
    EndEdit;
  end;
end;

{ The point of a shape that connectors hold on to }
procedure SiteOf(Shape: TSlideItem; Site: Integer; out X, Y: Double);
const
  { From the edge of the box to a circle in it, on a diagonal }
  Corner = (1 - 0.70710678118654752) / 2;
  RoundX: array[0..7] of Double = (0.5, Corner, 0, Corner, 0.5, 1 - Corner, 1, 1 - Corner);
  RoundY: array[0..7] of Double = (0, Corner, 0.5, 1 - Corner, 1, 1 - Corner, 0.5, Corner);
var
  U, V, S, C: Double;
begin
  if (Shape.Preset <> 'ellipse') and (Site <= 3) then
    Site := Site * 2;
  U := 0.5;
  V := 0.5;
  if (Site >= 0) and (Site <= 7) then
  begin
    U := RoundX[Site];
    V := RoundY[Site];
  end;
  if Shape.FlipH then
    U := 1 - U;
  if Shape.FlipV then
    V := 1 - V;
  U := (U - 0.5) * Shape.Width;
  V := (V - 0.5) * Shape.Height;
  SinCos(DegToRad(Shape.Rotation), S, C);
  X := Shape.X + Shape.Width / 2 + U * C - V * S;
  Y := Shape.Y + Shape.Height / 2 + U * S + V * C;
end;

{ Connectors go along with the shapes that they hold on to. }
procedure TSlideDocument.FollowConnectors;
var
  Page: TSlidePage;
  I: Integer;
  Item: TSlideItem;
  X1, Y1, X2, Y2: Double;
  Frame: TXmlNode;
  Follows: Boolean;

  procedure Follow(Id, Site: Integer; var X, Y: Double);
  var
    K: Integer;
  begin
    if Id < 0 then Exit;
    for K := 0 to Page.Items.Count - 1 do
      if (Page.Items[K].Id = IntToStr(Id)) and IsSelected(Page.Items[K].Path) then
      begin
        SiteOf(Page.Items[K], Site, X, Y);
        Follows := True;
        Exit;
      end;
  end;

begin
  Page := ReadPage(FCurrent);
  try
    for I := 0 to Page.Items.Count - 1 do
    begin
      Item := Page.Items[I];
      if not Item.IsConnector or IsSelected(Item.Path) and (Length(FSelected) = 1) then Continue;
      X1 := Item.X + IfThen(Item.FlipH, Item.Width, 0);
      X2 := Item.X + IfThen(Item.FlipH, 0, Item.Width);
      Y1 := Item.Y + IfThen(Item.FlipV, Item.Height, 0);
      Y2 := Item.Y + IfThen(Item.FlipV, 0, Item.Height);
      Follows := False;
      Follow(Item.StartShape, Item.StartSite, X1, Y1);
      Follow(Item.EndShape, Item.EndSite, X2, Y2);
      if not Follows then Continue;
      SetFrameOf(Item.Path, Min(X1, X2), Min(Y1, Y2), Abs(X2 - X1), Abs(Y2 - Y1));
      Frame := OwnFrame(OwnItem(Item.Path), nil);
      Frame.RemoveAttribute('flipH');
      Frame.RemoveAttribute('flipV');
      if X1 > X2 then
        Frame.SetAttribute('flipH', '1');
      if Y1 > Y2 then
        Frame.SetAttribute('flipV', '1');
    end;
  finally
    Page.Free;
  end;
end;

procedure TSlideDocument.MoveSelected(DX, DY: Double; Kind: TEditKind);
var
  I: Integer;
  Items: TFPList;
  Item, Outer: TSlideItem;
  ScaleX, ScaleY: Double;
begin
  if FSelected = nil then Exit;
  Items := FoundItems;
  BeginEdit(Kind);
  try
    for I := 0 to Items.Count - 1 do
    begin
      Item := TSlideItem(Items[I]);
      { A group has its own measure for what is in it. }
      ScaleX := 1;
      ScaleY := 1;
      Outer := GetPage(FCurrent).GroupOf(Item.Path);
      while Outer <> nil do
      begin
        if (Outer.ChildWidth > 0) and (Outer.Width > 0) then
          ScaleX := ScaleX * Outer.Width / Outer.ChildWidth;
        if (Outer.ChildHeight > 0) and (Outer.Height > 0) then
          ScaleY := ScaleY * Outer.Height / Outer.ChildHeight;
        Outer := GetPage(FCurrent).GroupOf(Outer.Path);
      end;
      SetFrameOf(Item.Path, Item.X + DX / ScaleX, Item.Y + DY / ScaleY, Item.Width, Item.Height,
        True);
    end;
    FollowConnectors;
  finally
    EndEdit;
    Items.Free;
  end;
end;

procedure TSlideDocument.SetAdjustOf(const Path: TNodePath; const Name: string; Value: Double);
var
  Shape, List: TXmlNode;
  I: Integer;
  Formula: string;
begin
  BeginEdit(ekNudge);
  try
    Shape := FEditor.Own(OwnLook(OwnItem(Path)), 'a:prstGeom');
    if Shape = nil then Exit;
    Formula := 'val ' + Whole(Value);
    List := FEditor.Need(Shape, 'a:avLst');
    for I := 0 to High(List.Items) do
      if List.Items[I].Attribute('name') = Name then
      begin
        FEditor.Own(List, I).SetAttribute('fmla', Formula);
        Exit;
      end;
    AddNode(List.Items, FPool.NewElement('a:gd', ['name', Name, 'fmla', Formula]));
    List.ItemsChanged := True;
  finally
    EndEdit;
  end;
end;

function TSlideDocument.CopySelected: string;
var
  Paths: TNodePaths;
  I: Integer;
  Item: TSlideItem;
  Part, Relations, Data, Done: string;
  Relation: TWordRelation;
begin
  Result := '';
  if FSelected = nil then Exit;
  Paths := SortedPaths(FSelected);
  Part := FSlides[FCurrent];
  Relations := '';
  Done := ' ';
  for I := 0 to High(Paths) do
  begin
    Item := GetPage(FCurrent).Find(Paths[I]);
    if Item = nil then Continue;
    Result := Result + Item.Outer.Write;
    for Relation in FPackage.RelationsFrom(Part) do
      if (Pos(' ' + Relation.Id + ' ', Done) = 0) and UsesRelation(Item.Outer, Relation.Id) then
      begin
        Done := Done + Relation.Id + ' ';
        Data := '';
        if not Relation.External and (Pos('/image', Relation.Kind) > 0) then
          Data := EncodeBase64(Media(FPackage.Target(Part, Relation.Id)));
        Relations := Relations + '<relation id="' + EscapeAttribute(Relation.Id) + '" kind="' +
          EscapeAttribute(Copy(Relation.Kind, LastDelimiter('/', Relation.Kind) + 1, MaxInt)) +
          '" target="' + EscapeAttribute(Relation.Target) + '" external="' +
          IntToStr(Ord(Relation.External)) + '">' + Data + '</relation>';
      end;
  end;
  if Result <> '' then
    Result := Letters + Relations + Result + StringReplace(Letters, '<', '</', []);
end;

{ Gives relations their new names. False when one leads nowhere here. }
function RenameRelations(Node: TXmlNode; Names: TStrings): Boolean;
var
  I: Integer;
begin
  Result := True;
  for I := 0 to High(Node.Attributes) do
    if (Copy(Node.Attributes[I].Name, 1, 2) = 'r:') and (Node.Attributes[I].Value <> '') then
      if Names.IndexOfName(Node.Attributes[I].Value) >= 0 then
        Node.SetAttribute(Node.Attributes[I].Name, Names.Values[Node.Attributes[I].Value])
      else
        Result := False;
  for I := 0 to High(Node.Items) do
    if Node.Items[I].Kind = xnElement then
      Result := RenameRelations(Node.Items[I], Names) and Result;
end;

function TSlideDocument.PasteItems(const Text: string): Boolean;
var
  Root, Item, Node: TXmlNode;
  Names, NewIds: TStringList;
  Data: TBytes;
  Id, Kind: string;
  Next: Integer;
  Paths: TNodePaths;

  procedure Renumber(ANode: TXmlNode);
  var
    I: Integer;
  begin
    if ANode.Name = 'p:cNvPr' then
    begin
      if ANode.Attribute('id') <> '' then
        NewIds.Values[ANode.Attribute('id')] := IntToStr(Next);
      ANode.SetAttribute('id', IntToStr(Next));
      Inc(Next);
      { It holds a number that stands for the old item. }
      DropChildren(ANode, ['a:extLst']);
    end;
    for I := 0 to High(ANode.Items) do
      if ANode.Items[I].Kind = xnElement then
        Renumber(ANode.Items[I]);
  end;

  { Connectors hold on to the new shapes, or to nothing. }
  procedure Reconnect(ANode: TXmlNode);
  var
    I: Integer;
  begin
    for I := High(ANode.Items) downto 0 do
      if (ANode.Items[I].Name = 'a:stCxn') or (ANode.Items[I].Name = 'a:endCxn') then
      begin
        Id := NewIds.Values[ANode.Items[I].Attribute('id')];
        if Id = '' then
        begin
          RemoveNodes(ANode.Items, I, 1);
          ANode.ItemsChanged := True;
        end
        else
          ANode.Items[I].SetAttribute('id', Id);
      end
      else if ANode.Items[I].Kind = xnElement then
        Reconnect(ANode.Items[I]);
  end;

begin
  Result := False;
  if (Copy(Text, 1, Length(Letters)) <> Letters) or (FSlides.Count = 0) then Exit;
  try
    Root := FPool.Parse(Text);
  except
    on EXmlError do Exit;
  end;
  Names := TStringList.Create;
  NewIds := TStringList.Create;
  BeginEdit;
  try
    for Item in Root.Items do
    begin
      if Item.Name <> 'relation' then Continue;
      Kind := Item.Attribute('kind');
      Id := '';
      if Item.Attribute('external') = '1' then
        Id := FPackage.AddRelation(FSlides[FCurrent], Kind, Item.Attribute('target'), True)
      else if (Kind = 'image') and DecodeBase64(Item.Text, Data) and (Data <> nil) then
        Id := FPackage.AddRelation(FSlides[FCurrent], 'image', FPackage.AddMedia(
          Copy(LowerCase(ExtractFileExt(Item.Attribute('target'))), 2, MaxInt), Data));
      if Id <> '' then
        Names.Values[Item.Attribute('id')] := Id;
    end;
    Next := NextShapeId;
    Paths := nil;
    for Item in Root.Items do
      if IsItemName(Item.Name) then
      begin
        Node := FEditor.CopyAll(Item);
        { Charts and the like need parts that did not come along. }
        if not RenameRelations(Node, Names) then Continue;
        Renumber(Node);
        SetLength(Paths, Length(Paths) + 1);
        Paths[High(Paths)] := AddItem(Node);
      end;
    Result := Paths <> nil;
    if Result then
    begin
      Reconnect(OwnAt(TreePath));
      FSelected := Paths;
      FHasCaret := False;
    end;
  finally
    EndEdit;
    NewIds.Free;
    Names.Free;
  end;
end;

procedure TSlideDocument.DuplicateSelected(DX, DY: Double);
begin
  if FSelected = nil then Exit;
  BeginEdit;
  try
    if PasteItems(CopySelected) then
    begin
      { The new items are on the page from now on. }
      FPages[FCurrent] := nil;
      MoveSelected(DX, DY);
    end;
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.Reorder(Order: TShapeOrder);
var
  Path: TNodePath;
  Parent, Node: TXmlNode;
  Places: array of Integer;
  I, At, New, From: Integer;
begin
  if Length(FSelected) <> 1 then Exit;
  Path := ParentPath(FSelected[0]);
  From := FSelected[0][High(FSelected[0])];
  Node := FPackage.Root(FSlides[FCurrent]);
  for I := 0 to High(Path) do
    Node := Node.Items[Path[I]];
  Places := nil;
  At := -1;
  for I := 0 to High(Node.Items) do
    if IsItemName(Node.Items[I].Name) then
    begin
      if I = From then
        At := Length(Places);
      Insert(I, Places, Length(Places));
    end;
  case Order of
    soFront: New := High(Places);
    soBack: New := 0;
    soForward: New := At + 1;
  else
    New := At - 1;
  end;
  if (At < 0) or (New = At) or (New < 0) or (New > High(Places)) then Exit;
  BeginEdit;
  try
    Parent := OwnAt(Path);
    Node := Parent.Items[From];
    { Only who stands in the places changes. What is between them stays. }
    if New > At then
      for I := At to New - 1 do
        Parent.Items[Places[I]] := Parent.Items[Places[I + 1]]
    else
      for I := At downto New + 1 do
        Parent.Items[Places[I]] := Parent.Items[Places[I - 1]];
    Parent.Items[Places[New]] := Node;
    Parent.ItemsChanged := True;
    FSelected[0] := PathWith(Path, Places[New]);
    FCaret.Item := Copy(FSelected[0]);
    FAnchor.Item := Copy(FSelected[0]);
  finally
    EndEdit;
  end;
end;

{ The box around some items }
procedure BoundsOf(Items: TFPList; out X1, Y1, X2, Y2: Double);
var
  I: Integer;
begin
  X1 := 1E30;
  Y1 := 1E30;
  X2 := -1E30;
  Y2 := -1E30;
  for I := 0 to Items.Count - 1 do
    with TSlideItem(Items[I]) do
    begin
      X1 := Min(X1, X);
      Y1 := Min(Y1, Y);
      X2 := Max(X2, X + Width);
      Y2 := Max(Y2, Y + Height);
    end;
end;

procedure TSlideDocument.Group;
var
  Paths: TNodePaths;
  I, At: Integer;
  Items: TFPList;
  X1, Y1, X2, Y2: Double;
  Tree, Node: TXmlNode;
  Id, Place, Size: string;
begin
  if Length(FSelected) < 2 then Exit;
  Items := FoundItems;
  try
    { Placeholders and tables do not go into groups, as in PowerPoint. }
    for I := 0 to Items.Count - 1 do
      with TSlideItem(Items[I]) do
        if (Length(Path) <> 3) or not (Kind in [ikShape, ikPicture, ikGroup]) or
          (Holder <> '') then
          Exit;
    BoundsOf(Items, X1, Y1, X2, Y2);
  finally
    Items.Free;
  end;
  Paths := SortedPaths(FSelected);
  BeginEdit;
  try
    Id := IntToStr(NextShapeId);
    Place := 'x="' + Whole(X1) + '" y="' + Whole(Y1) + '"/>';
    Size := 'cx="' + Whole(X2 - X1) + '" cy="' + Whole(Y2 - Y1) + '"/>';
    Node := FEditor.Make('<p:grpSp><p:nvGrpSpPr><p:cNvPr id="' + Id + '" name="Group ' + Id +
      '"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off ' + Place + '<a:ext ' +
      Size + '<a:chOff ' + Place + '<a:chExt ' + Size + '</a:xfrm></p:grpSpPr></p:grpSp>');
    Tree := OwnAt(TreePath);
    for I := 0 to High(Paths) do
      AddNode(Node.Items, Tree.Items[Paths[I][2]]);
    Node.ItemsChanged := True;
    { The group stands where the topmost of them stood. }
    At := Paths[High(Paths)][2];
    Tree.Items[At] := Node;
    for I := High(Paths) - 1 downto 0 do
      RemoveNodes(Tree.Items, Paths[I][2], 1);
    Tree.ItemsChanged := True;
    SelectNew(PathWith(TreePath, At - High(Paths)));
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.Ungroup;
var
  Item, Child: TSlideItem;
  I, K, At: Integer;
  Parent, Node, Look: TXmlNode;
  Path: TNodePath;
  Nodes: TXmlNodes;
  SX, SY, S, C, X, Y, W, H, DX, DY, Turn: Double;
begin
  Item := SelectedItem;
  if (Item = nil) or (Item.Kind <> ikGroup) then Exit;
  Path := Copy(FSelected[0]);
  BeginEdit;
  try
    SX := 1;
    SY := 1;
    if Item.ChildWidth > 0 then
      SX := Item.Width / Item.ChildWidth;
    if Item.ChildHeight > 0 then
      SY := Item.Height / Item.ChildHeight;
    SinCos(DegToRad(Item.Rotation), S, C);
    for I := 0 to Item.Count - 1 do
    begin
      Child := Item[I];
      if Child.Kind = ikHidden then Continue;
      W := Child.Width * SX;
      H := Child.Height * SY;
      { What lies on its side grows the other way. }
      Turn := Child.Rotation - 180 * Floor(Child.Rotation / 180);
      if (Turn >= 45) and (Turn < 135) then
      begin
        W := Child.Width * SY;
        H := Child.Height * SX;
      end;
      { The middle turns with the group. }
      DX := (Child.X + Child.Width / 2 - Item.ChildX) * SX - Item.Width / 2;
      DY := (Child.Y + Child.Height / 2 - Item.ChildY) * SY - Item.Height / 2;
      if Item.FlipH then
        DX := -DX;
      if Item.FlipV then
        DY := -DY;
      X := Item.X + Item.Width / 2 + DX * C - DY * S;
      Y := Item.Y + Item.Height / 2 + DX * S + DY * C;
      Turn := Child.Rotation;
      if Item.FlipH <> Item.FlipV then
        Turn := -Turn;
      SetFrame(Child.Path, X - W / 2, Y - H / 2, W, H, Turn + Item.Rotation,
        Child.FlipH <> Item.FlipH, Child.FlipV <> Item.FlipV);
    end;
    Node := OwnAt(Path);
    Look := Node.Child('p:grpSpPr');
    Nodes := nil;
    for I := 0 to High(Node.Items) do
      if IsItemName(Node.Items[I].Name) then
      begin
        Parent := FEditor.Own(Node, I);
        AddNode(Nodes, Parent);
        { What the group is filled with goes to those that show it. }
        if (Look <> nil) and (NodeAt(Parent, 'p:spPr/a:grpFill') <> nil) then
          for K := 0 to High(Look.Items) do
            case Look.Items[K].Name of
              'a:solidFill', 'a:gradFill', 'a:pattFill', 'a:blipFill':
                begin
                  DropChildren(OwnLook(Parent), ['a:grpFill']);
                  PutChild(OwnLook(Parent), Look.Items[K], LookOrder);
                end;
            end;
      end;
    At := Path[High(Path)];
    Path := ParentPath(Path);
    Parent := OwnAt(Path);
    RemoveNodes(Parent.Items, At, 1);
    Parent.ItemsChanged := True;
    FHasCaret := False;
    SetLength(FSelected, Length(Nodes));
    for I := 0 to High(Nodes) do
    begin
      InsertNode(Parent.Items, At + I, Nodes[I]);
      FSelected[I] := PathWith(Path, At + I);
    end;
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.AlignSelected(How: TAlignItems);
var
  I: Integer;
  Items: TFPList;
  X1, Y1, X2, Y2, NewX, NewY: Double;
begin
  Items := FoundItems;
  BeginEdit;
  try
    BoundsOf(Items, X1, Y1, X2, Y2);
    if Items.Count = 1 then
    begin
      { A single item goes by the slide. }
      X1 := 0;
      Y1 := 0;
      X2 := FWidth;
      Y2 := FHeight;
    end;
    for I := 0 to Items.Count - 1 do
      with TSlideItem(Items[I]) do
      begin
        NewX := X;
        NewY := Y;
        case How of
          aiLeft: NewX := X1;
          aiCenter: NewX := (X1 + X2 - Width) / 2;
          aiRight: NewX := X2 - Width;
          aiTop: NewY := Y1;
          aiMiddle: NewY := (Y1 + Y2 - Height) / 2;
          aiBottom: NewY := Y2 - Height;
        end;
        SetFrameOf(Path, NewX, NewY, Width, Height, True);
      end;
    FollowConnectors;
  finally
    EndEdit;
    Items.Free;
  end;
end;

function CompareLeft(A, B: Pointer): Integer;
begin
  Result := CompareValue(TSlideItem(A).X, TSlideItem(B).X);
end;

function CompareTop(A, B: Pointer): Integer;
begin
  Result := CompareValue(TSlideItem(A).Y, TSlideItem(B).Y);
end;

procedure TSlideDocument.DistributeSelected(Vertical: Boolean);
var
  I: Integer;
  Items: TFPList;
  Sum, Gap, At, X1, Y1, X2, Y2: Double;
begin
  Items := FoundItems;
  try
    if Items.Count < 3 then Exit;
    if Vertical then
      Items.Sort(@CompareTop)
    else
      Items.Sort(@CompareLeft);
    BoundsOf(Items, X1, Y1, X2, Y2);
    Sum := 0;
    for I := 0 to Items.Count - 1 do
      if Vertical then
        Sum := Sum + TSlideItem(Items[I]).Height
      else
        Sum := Sum + TSlideItem(Items[I]).Width;
    At := X1;
    Gap := (X2 - X1 - Sum) / (Items.Count - 1);
    if Vertical then
    begin
      At := Y1;
      Gap := (Y2 - Y1 - Sum) / (Items.Count - 1);
    end;
    BeginEdit;
    try
      for I := 0 to Items.Count - 1 do
        with TSlideItem(Items[I]) do
          if Vertical then
          begin
            SetFrameOf(Path, X, At, Width, Height, True);
            At := At + Height + Gap;
          end
          else
          begin
            SetFrameOf(Path, At, Y, Width, Height, True);
            At := At + Width + Gap;
          end;
      FollowConnectors;
    finally
      EndEdit;
    end;
  finally
    Items.Free;
  end;
end;

procedure TSlideDocument.SetFill(Color: TSlideColor);
var
  Items: TFPList;
  I: Integer;
  Node: TXmlNode;

  procedure Change(Item: TSlideItem);
  var
    K: Integer;
    Look: TXmlNode;
  begin
    for K := 0 to Item.Count - 1 do
      Change(Item[K]);
    if (Item.Kind <> ikShape) or Item.IsConnector then Exit;
    Look := OwnLook(OwnItem(Item.Path));
    DropChildren(Look, FillNames);
    PutChild(Look, FEditor.CopyAll(Node), LookOrder);
  end;

begin
  if FSelected = nil then Exit;
  Items := FoundItems;
  BeginEdit;
  try
    if Color = NoColor then
      Node := FEditor.Make('<a:noFill/>')
    else
      Node := FEditor.Make('<a:solidFill>' + ColorXml(Color) + '</a:solidFill>');
    for I := 0 to Items.Count - 1 do
      if TSlideItem(Items[I]).Kind = ikTable then
        ChangeCells(TSlideItem(Items[I]).Path, Node, '')
      else
        Change(TSlideItem(Items[I]));
  finally
    EndEdit;
    Items.Free;
  end;
end;

procedure TSlideDocument.SetStroke(Color: TSlideColor; W: Double; const Dash: string);
var
  Items: TFPList;
  I: Integer;

  procedure Change(Item: TSlideItem);
  var
    K: Integer;
    Look, Line: TXmlNode;
    Shown: TSlideColor;
  begin
    for K := 0 to Item.Count - 1 do
      Change(Item[K]);
    if not (Item.Kind in [ikShape, ikPicture]) then Exit;
    Look := OwnLook(OwnItem(Item.Path));
    Line := FEditor.Own(Look, 'a:ln');
    if Line = nil then
    begin
      Line := FEditor.Make('<a:ln/>');
      PutChild(Look, Line, LookOrder);
      if Item.Stroke.IsDrawn then
        Line.SetAttribute('w', Whole(Item.Stroke.Width));
    end;
    if (Color <> NoColor) or not Item.Stroke.IsDrawn then
    begin
      Shown := Color;
      if Shown = NoColor then
        Shown := $FF000000;
      DropChildren(Line, FillNames);
      PutChild(Line, FEditor.Make('<a:solidFill>' + ColorXml(Shown) + '</a:solidFill>'),
        LineOrder);
    end;
    if W > 0 then
      Line.SetAttribute('w', Whole(Min(W, 20116800)));
    if Dash <> '' then
    begin
      DropChildren(Line, ['a:custDash']);
      PutChild(Line, FPool.NewElement('a:prstDash', ['val', Dash]), LineOrder);
    end;
  end;

begin
  if FSelected = nil then Exit;
  Items := FoundItems;
  BeginEdit;
  try
    for I := 0 to Items.Count - 1 do
      Change(TSlideItem(Items[I]));
  finally
    EndEdit;
    Items.Free;
  end;
end;

procedure TSlideDocument.ClearStroke;
var
  Items: TFPList;
  I: Integer;

  procedure Change(Item: TSlideItem);
  var
    K: Integer;
  begin
    for K := 0 to Item.Count - 1 do
      Change(Item[K]);
    if Item.Kind in [ikShape, ikPicture] then
      PutChild(OwnLook(OwnItem(Item.Path)), FEditor.Make('<a:ln><a:noFill/></a:ln>'), LookOrder);
  end;

begin
  if FSelected = nil then Exit;
  Items := FoundItems;
  BeginEdit;
  try
    for I := 0 to Items.Count - 1 do
      Change(TSlideItem(Items[I]));
  finally
    EndEdit;
    Items.Free;
  end;
end;

procedure TSlideDocument.SetPreset(const Preset: string);
var
  Items: TFPList;
  I: Integer;
  Look: TXmlNode;
  Item: TSlideItem;
begin
  if FSelected = nil then Exit;
  Items := FoundItems;
  BeginEdit;
  try
    for I := 0 to Items.Count - 1 do
    begin
      Item := TSlideItem(Items[I]);
      if not (Item.Kind in [ikShape, ikPicture]) or Item.IsConnector then Continue;
      Look := OwnLook(OwnItem(Item.Path));
      DropChildren(Look, ['a:custGeom']);
      PutChild(Look, FEditor.Make('<a:prstGeom prst="' + Preset +
        '"><a:avLst/></a:prstGeom>'), LookOrder);
    end;
  finally
    EndEdit;
    Items.Free;
  end;
end;

{ Tables }

function TSlideDocument.CanChangeTable(Change: TTableChange): Boolean;
var
  Item: TSlideItem;
  R, C, I, K: Integer;
  HasMerges: Boolean;
  Data: TSlideCell;

  { A cell that belongs to no other }
  function IsPlain(Row, Cell: Integer): Boolean;
  begin
    IsPlain := False;
    if (Row <= High(Item.Rows)) and (Cell <= High(Item.Rows[Row])) then
      with Item.Rows[Row][Cell] do
        IsPlain := not Merged and (ColSpan <= 1) and (RowSpan <= 1);
  end;

begin
  Result := False;
  if not FHasCaret or (FCaret.Row < 0) then Exit;
  Item := GetPage(FCurrent).Find(FCaret.Item);
  if Item = nil then Exit;
  R := FCaret.Row;
  C := FCaret.Cell;
  HasMerges := False;
  for I := 0 to High(Item.Rows) do
    for K := 0 to High(Item.Rows[I]) do
      HasMerges := HasMerges or not IsPlain(I, K);
  Data := Item.Rows[R][C];
  { Rows and columns of a table with merged cells are left alone, as in the original. }
  case Change of
    tcDeleteRow: Result := not HasMerges and (Length(Item.Rows) > 1);
    tcDeleteColumn: Result := not HasMerges and (Length(Item.ColumnWidths) > 1);
    tcMergeRight: Result := (Data.RowSpan <= 1) and IsPlain(R, C + Max(1, Data.ColSpan));
    tcMergeDown: Result := (Data.ColSpan <= 1) and IsPlain(R + Max(1, Data.RowSpan), C);
    tcSplit: Result := (Data.ColSpan > 1) or (Data.RowSpan > 1);
  else
    Result := not HasMerges;
  end;
end;

function TSlideDocument.ChangeTable(Change: TTableChange): Boolean;
var
  Item: TSlideItem;
  Table, Grid, Cell, Other, Row: TXmlNode;
  Rows: TXmlNodes;
  R, C, I, K, At, NewRow, NewCell: Integer;
  W, H: Double;
  Data: TSlideCell;

  procedure Merge(OtherRow, OtherCell, Span: Integer; const SpanName, MergeName: string);
  var
    Body: TXmlNode;
    N: Integer;
  begin
    Cell := OwnCell(Rows[R], C);
    Other := OwnCell(Rows[OtherRow], OtherCell);
    { The text of the other cell goes below that of this one. }
    if Item.Rows[OtherRow][OtherCell].Body.HasLetters then
    begin
      Body := FEditor.Need(Cell, 'a:txBody');
      if not Data.Body.HasLetters then
        for N := High(Body.Items) downto 0 do
          if Body.Items[N].Name = 'a:p' then
            RemoveNodes(Body.Items, N, 1);
      for N := 0 to High(Other.Child('a:txBody').Items) do
        if Other.Child('a:txBody').Items[N].Name = 'a:p' then
          AddNode(Body.Items, Other.Child('a:txBody').Items[N]);
      Body.ItemsChanged := True;
    end;
    FEditor.Clear(FEditor.Need(Other, 'a:txBody'));
    Cell.SetAttribute(SpanName, IntToStr(Span + 1));
    Other.SetAttribute(MergeName, '1');
  end;

begin
  Result := CanChangeTable(Change);
  if not Result then Exit;
  Item := GetPage(FCurrent).Find(FCaret.Item);
  R := FCaret.Row;
  C := FCaret.Cell;
  Data := Item.Rows[R][C];
  BeginEdit;
  try
    OwnRows(Item.Path, Table, Rows);
    W := Item.Width;
    H := Item.Height;
    NewRow := R;
    NewCell := C;
    case Change of
      tcRowAbove, tcRowBelow:
        begin
          Row := FEditor.CopyAll(Rows[R]);
          for I := 0 to High(Row.Items) do
            if Row.Items[I].Name = 'a:tc' then
              FEditor.Clear(FEditor.Need(Row.Items[I], 'a:txBody'));
          { It holds a number that stands for the old row. }
          DropChildren(Row, ['a:extLst']);
          NewRow := R + Ord(Change = tcRowBelow);
          InsertNode(Table.Items, Table.IndexOf(Rows[R]) + NewRow - R, Row);
          H := H + Item.RowHeights[R];
        end;
      tcDeleteRow:
        begin
          RemoveNodes(Table.Items, Table.IndexOf(Rows[R]), 1);
          H := H - Item.RowHeights[R];
          NewRow := Min(R, High(Rows) - 1);
        end;
      tcColumnLeft, tcColumnRight, tcDeleteColumn:
        begin
          Grid := FEditor.Own(Table, 'a:tblGrid');
          At := NthChild(Grid, 'a:gridCol', C);
          if Change = tcDeleteColumn then
          begin
            RemoveNodes(Grid.Items, At, 1);
            W := W - Item.ColumnWidths[C];
            NewCell := Min(C, High(Item.ColumnWidths) - 1);
          end
          else
          begin
            NewCell := C + Ord(Change = tcColumnRight);
            InsertNode(Grid.Items, At + NewCell - C, FPool.NewElement('a:gridCol',
              ['w', Whole(Item.ColumnWidths[C])]));
            W := W + Item.ColumnWidths[C];
          end;
          Grid.ItemsChanged := True;
          for I := 0 to High(Rows) do
          begin
            At := NthChild(Rows[I], 'a:tc', C);
            if At < 0 then Continue;
            if Change = tcDeleteColumn then
              RemoveNodes(Rows[I].Items, At, 1)
            else
            begin
              Cell := FEditor.CopyAll(Rows[I].Items[At]);
              FEditor.Clear(FEditor.Need(Cell, 'a:txBody'));
              InsertNode(Rows[I].Items, At + NewCell - C, Cell);
            end;
            Rows[I].ItemsChanged := True;
          end;
        end;
      tcMergeRight:
        Merge(R, C + Max(1, Data.ColSpan), Max(1, Data.ColSpan), 'gridSpan', 'hMerge');
      tcMergeDown:
        Merge(R + Max(1, Data.RowSpan), C, Max(1, Data.RowSpan), 'rowSpan', 'vMerge');
      tcSplit:
        for I := R to Min(High(Rows), R + Max(1, Data.RowSpan) - 1) do
          for K := C to Min(CountOf(Rows[I], 'a:tc'), C + Max(1, Data.ColSpan)) - 1 do
          begin
            Cell := OwnCell(Rows[I], K);
            Cell.RemoveAttribute('gridSpan');
            Cell.RemoveAttribute('rowSpan');
            Cell.RemoveAttribute('hMerge');
            Cell.RemoveAttribute('vMerge');
          end;
    end;
    Table.ItemsChanged := True;
    FCaret := TextPlace(Item.Path, 0, 0, NewRow, NewCell);
    FAnchor := FCaret;
    Cell := FEditor.Own(OwnFrame(OwnItem(Item.Path), nil), 'a:ext');
    if Cell <> nil then
    begin
      SetValue(Cell, 'cx', Whole(W));
      SetValue(Cell, 'cy', Whole(H));
    end;
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.SetTableStyle(const Id: string);
var
  Item: TSlideItem;
  Table, Look: TXmlNode;
  Rows: TXmlNodes;
begin
  Item := SelectedItem;
  if (Item = nil) or (Item.Kind <> ikTable) then Exit;
  BeginEdit;
  try
    OwnRows(Item.Path, Table, Rows);
    Look := FEditor.Need(Table, 'a:tblPr');
    DropChildren(Look, ['a:tableStyle']);
    PutChild(Look, FEditor.Make('<a:tableStyleId>' + Id + '</a:tableStyleId>'), TableOrder);
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.SetTableFlag(Flag: TTableFlag; Value: Boolean);
var
  Item: TSlideItem;
  Table, Look: TXmlNode;
  Rows: TXmlNodes;
begin
  Item := SelectedItem;
  if (Item = nil) or (Item.Kind <> ikTable) then Exit;
  BeginEdit;
  try
    OwnRows(Item.Path, Table, Rows);
    Look := FEditor.Need(Table, 'a:tblPr');
    if Value then
      Look.SetAttribute(FlagNames[Flag], '1')
    else
      Look.RemoveAttribute(FlagNames[Flag]);
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.SetColumnWidth(const Path: TNodePath; Col: Integer; W: Double);
var
  Item: TSlideItem;
  Table, Grid, Size: TXmlNode;
  Rows: TXmlNodes;
begin
  Item := GetPage(FCurrent).Find(Path);
  if (Item = nil) or (Col > High(Item.ColumnWidths)) then Exit;
  W := Max(1, Round(W));
  BeginEdit(ekNudge);
  try
    OwnRows(Path, Table, Rows);
    Grid := FEditor.Own(Table, 'a:tblGrid');
    FEditor.Own(Grid, NthChild(Grid, 'a:gridCol', Col)).SetAttribute('w', Whole(W));
    Size := FEditor.Own(OwnFrame(OwnItem(Path), nil), 'a:ext');
    if Size <> nil then
      Size.SetAttribute('cx', Whole(Sum(Item.ColumnWidths) - Item.ColumnWidths[Col] + W));
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.SetRowHeight(const Path: TNodePath; Row: Integer; H: Double);
var
  Item: TSlideItem;
  Table, Size: TXmlNode;
  Rows: TXmlNodes;
begin
  Item := GetPage(FCurrent).Find(Path);
  if (Item = nil) or (Row > High(Item.RowHeights)) then Exit;
  H := Max(1, Round(H));
  BeginEdit(ekNudge);
  try
    OwnRows(Path, Table, Rows);
    Rows[Row].SetAttribute('h', Whole(H));
    Size := FEditor.Own(OwnFrame(OwnItem(Path), nil), 'a:ext');
    if Size <> nil then
      Size.SetAttribute('cy', Whole(Sum(Item.RowHeights) - Item.RowHeights[Row] + H));
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.NextCell(Forward: Boolean);
var
  Item: TSlideItem;
  R, C: Integer;
begin
  if not FHasCaret or (FCaret.Row < 0) then Exit;
  Item := GetPage(FCurrent).Find(FCaret.Item);
  if Item = nil then Exit;
  R := FCaret.Row;
  C := FCaret.Cell;
  repeat
    if Forward then
      Inc(C)
    else
      Dec(C);
    if C < 0 then
    begin
      Dec(R);
      if R < 0 then Exit;
      C := High(Item.Rows[R]);
    end
    else if C > High(Item.Rows[R]) then
    begin
      Inc(R);
      C := 0;
      if R > High(Item.Rows) then
      begin
        if ChangeTable(tcRowBelow) then
          SetCaret(TextPlace(FCaret.Item, 0, 0, R, 0));
        Exit;
      end;
    end;
  until not Item.Rows[R][C].Merged;
  SetCaret(TextPlace(FCaret.Item, 0, 0, R, C));
  SelectAll;
end;

{ Slides }

function TSlideDocument.OwnSlideList: TXmlNode;
var
  Root: TXmlNode;
  I: Integer;
begin
  Root := OwnRoot(FPackage.MainName);
  Result := FEditor.Own(Root, 'p:sldIdLst');
  if Result <> nil then Exit;
  Result := FEditor.Make('<p:sldIdLst/>');
  { Behind the lists of masters }
  I := 0;
  while (I < Length(Root.Items)) and ((Root.Items[I].Kind <> xnElement) or
    (Pos('MasterIdLst', Root.Items[I].Name) > 0)) do
    Inc(I);
  InsertNode(Root.Items, I, Result);
  Root.ItemsChanged := True;
end;

function TSlideDocument.InsertSlide(Root: TXmlNode; After: Integer): string;
const
  SmallestId = 256;
  LargestId = 2147483647;
var
  List, Item: TXmlNode;
  Relation: string;
  Id, Value: Int64;
  I, At: Integer;
  Taken: Boolean;
begin
  Result := FPackage.AddXmlPart('ppt/slides/slide%d.xml', SlideType, Root);
  Relation := FPackage.AddRelation(FPackage.MainName, 'slide', Result);
  List := OwnSlideList;
  Id := SmallestId;
  At := 0;
  for I := 0 to High(List.Items) do
    if List.Items[I].Name = 'p:sldId' then
    begin
      Value := Round(EmuOf(List.Items[I], 'id', 0));
      if (Value >= Id) and (Value <= LargestId) then
        Id := Value + 1;
      if (After >= 0) and (List.Items[I].Attribute('r:id') = FSlideIds[After]) then
        At := I + 1;
    end;
  if Id > LargestId then
  begin
    { The largest number is taken, so a free one is looked for. }
    Id := SmallestId - 1;
    repeat
      Inc(Id);
      Taken := False;
      for Item in List.Items do
        Taken := Taken or (Item.Attribute('id') = IntToStr(Id));
    until not Taken;
  end;
  InsertNode(List.Items, At, FPool.NewElement('p:sldId', ['id', IntToStr(Id), 'r:id', Relation]));
  List.ItemsChanged := True;
  FCurrent := After + 1;
  FSelected := nil;
  FHasCaret := False;
end;

function LayoutNumber(const Name: string): Integer;
const
  Start = 'ppt/slideLayouts/slideLayout';
begin
  Result := 0;
  if (Copy(Name, 1, Length(Start)) = Start) and (ExtractFileExt(Name) = '.xml') then
    Result := StrToIntDef(Copy(Name, Length(Start) + 1, Length(Name) - Length(Start) - 4), 0);
end;

function IsKnownLayout(const Name: string): Boolean;
var
  K: Integer;
begin
  Result := False;
  for K := 0 to High(BuiltInLayouts) do
    Result := Result or (BuiltInLayouts[K].Name = Name);
end;

function TSlideDocument.Layouts: TSlideLayouts;
var
  Info: TSlideLayoutInfo;
  I, K: Integer;
  HasOther, IsThere: Boolean;
begin
  Result := nil;
  HasOther := False;
  for I := 0 to High(FPackage.Parts) do
    if not FPackage.Parts[I].Removed and (LayoutNumber(FPackage.Parts[I].Name) > 0) then
    begin
      Info.PartName := FPackage.Parts[I].Name;
      Info.Name := AttributeAt(FPackage.Root(Info.PartName), 'p:cSld', 'name');
      if Info.Name = '' then
        Info.Name := 'slideLayout' + IntToStr(LayoutNumber(Info.PartName));
      Info.IsBuiltIn := False;
      K := Length(Result);
      while (K > 0) and (LayoutNumber(Result[K - 1].PartName) > LayoutNumber(Info.PartName)) do
        Dec(K);
      Insert(Info, Result, K);
      HasOther := HasOther or not IsKnownLayout(Info.Name) and
        (LayoutHolders(Info.PartName) <> nil);
    end;
  { A file without real layouts gets those that everybody knows. }
  if HasOther then Exit;
  for K := 0 to High(BuiltInLayouts) do
  begin
    IsThere := False;
    for I := 0 to High(Result) do
      IsThere := IsThere or (Result[I].Name = BuiltInLayouts[K].Name);
    if IsThere then Continue;
    Info.PartName := '';
    Info.Name := BuiltInLayouts[K].Name;
    Info.IsBuiltIn := True;
    Insert(Info, Result, Length(Result));
  end;
end;

function TSlideDocument.LayoutOf(Index: Integer): string;
begin
  Result := '';
  if GetPage(Index).LayoutPart <> '' then
    Result := AttributeAt(FPackage.Root(GetPage(Index).LayoutPart), 'p:cSld', 'name');
end;

{ The p:ph of the places of a layout that slides fill themselves }
function TSlideDocument.LayoutHolders(const PartName: string): TXmlNodes;
var
  Tree, Item, Holder: TXmlNode;
begin
  Result := nil;
  Tree := NodeAt(FPackage.Root(PartName), 'p:cSld/p:spTree');
  if Tree = nil then Exit;
  for Item in Tree.Items do
    if Item.Name = 'p:sp' then
    begin
      Holder := NodeAt(Item, 'p:nvSpPr/p:nvPr/p:ph');
      if Holder <> nil then
        case Holder.Attribute('type') of
          'dt', 'ftr', 'sldNum', 'hdr', 'sldImg': ;
        else
          AddNode(Result, Holder);
        end;
    end;
end;

{ A placeholder. Without a frame of its own it goes where the layout puts it. }
function HolderXml(const Kind, Index: string; Id: Integer; const Frame: string): string;
begin
  Result := 'Placeholder ';
  if (Kind = 'title') or (Kind = 'ctrTitle') then
    Result := 'Title ';
  Result := '<p:sp><p:nvSpPr><p:cNvPr id="' + IntToStr(Id) + '" name="' + Result +
    IntToStr(Id) + '"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph';
  if Kind <> '' then
    Result := Result + ' type="' + EscapeAttribute(Kind) + '"';
  if Index <> '' then
    Result := Result + ' idx="' + EscapeAttribute(Index) + '"';
  Result := Result + '/></p:nvPr></p:nvSpPr><p:spPr>' + Frame + '</p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>';
end;

{ The part of a layout. One of those that everybody knows is made now. }
function TSlideDocument.LayoutPartOf(const Layout: TSlideLayoutInfo): string;
var
  I, K: Integer;
  Id: Int64;
  Xml, Master, Relation: string;
  List, Item: TXmlNode;
begin
  if not Layout.IsBuiltIn then
    Exit(Layout.PartName);
  Result := '';
  Master := '';
  if FSlides.Count > 0 then
    Master := GetPage(FCurrent).MasterPart;
  if Master = '' then
    Master := FPackage.RelatedPart(FPackage.MainName, 'slideMaster');
  I := High(BuiltInLayouts);
  while (I > 0) and (BuiltInLayouts[I].Name <> Layout.Name) do
    Dec(I);
  if Master = '' then Exit;
  Xml := '<p:sldLayout ' + SlideSpaces + ' type="' + BuiltInLayouts[I].Kind +
    '" preserve="1"><p:cSld name="' + BuiltInLayouts[I].Name + '"><p:spTree>' + EmptyTree;
  for K := 0 to BuiltInLayouts[I].Count - 1 do
    with BuiltInLayouts[I].Places[K] do
      Xml := Xml + HolderXml(Kind, Index, K + 2, FrameXml('a:xfrm', X * FWidth / 12192000,
        Y * FHeight / 6858000, W * FWidth / 12192000, H * FHeight / 6858000));
  Xml := Xml + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>' +
    '</p:sldLayout>';
  Result := FPackage.AddXmlPart('ppt/slideLayouts/slideLayout%d.xml', LayoutType,
    FEditor.Make(Xml));
  FPackage.AddRelation(Result, 'slideMaster', Master);
  Relation := FPackage.AddRelation(Master, 'slideLayout', Result);
  { The master lists its layouts, each with a number that is used nowhere else. }
  Id := 2147483648;
  List := FPackage.Root(FPackage.MainName).Child('p:sldMasterIdLst');
  if List <> nil then
    for Item in List.Items do
      Id := Max(Id, Round(EmuOf(Item, 'id', 0)));
  List := FEditor.Own(OwnRoot(Master), 'p:sldLayoutIdLst');
  if List = nil then Exit;
  for Item in List.Items do
    Id := Max(Id, Round(EmuOf(Item, 'id', 0)));
  AddNode(List.Items, FPool.NewElement('p:sldLayoutId', ['id', IntToStr(Id + 1), 'r:id',
    Relation]));
  List.ItemsChanged := True;
end;

procedure TSlideDocument.AddSlide(const Layout: TSlideLayoutInfo);
var
  Part, Xml, Name: string;
  Holders: TXmlNodes;
  I: Integer;
begin
  BeginEdit;
  try
    Part := LayoutPartOf(Layout);
    Holders := nil;
    if Part <> '' then
      Holders := LayoutHolders(Part);
    Xml := '<p:sld ' + SlideSpaces + '><p:cSld><p:spTree>' + EmptyTree;
    for I := 0 to High(Holders) do
      Xml := Xml + HolderXml(Holders[I].Attribute('type'), Holders[I].Attribute('idx'), I + 2,
        '');
    Name := InsertSlide(FEditor.Make(Xml + '</p:spTree></p:cSld><p:clrMapOvr>' +
      '<a:masterClrMapping/></p:clrMapOvr></p:sld>'), Min(FCurrent, FSlides.Count - 1));
    if Part <> '' then
      FPackage.AddRelation(Name, 'slideLayout', Part);
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.DuplicateSlide;
var
  Root: TXmlNode;
  Old, Name, Target: string;
  Relation: TWordRelation;
  Names: TStringList;
begin
  if FSlides.Count = 0 then Exit;
  Names := TStringList.Create;
  BeginEdit;
  try
    Old := FSlides[FCurrent];
    Root := FEditor.CopyAll(FPackage.Root(Old));
    Name := InsertSlide(Root, FCurrent);
    for Relation in FPackage.RelationsFrom(Old) do
    begin
      { Notes and comments belong to one slide. }
      if (Pos('/notesSlide', Relation.Kind) > 0) or (Pos('/comments', Relation.Kind) > 0) then
        Continue;
      Target := Relation.Target;
      if not Relation.External then
        Target := FPackage.Target(Old, Relation.Id);
      Names.Values[Relation.Id] := FPackage.AddRelation(Name, Copy(Relation.Kind,
        LastDelimiter('/', Relation.Kind) + 1, MaxInt), Target, Relation.External);
    end;
    RenameRelations(Root, Names);
  finally
    EndEdit;
    Names.Free;
  end;
end;

procedure TSlideDocument.DeleteSlide;
var
  List: TXmlNode;
  I: Integer;
  Name: string;
  Relation: TWordRelation;
  Names: TStringArray;
begin
  if FSlides.Count < 2 then Exit;
  BeginEdit;
  try
    Name := FSlides[FCurrent];
    List := OwnSlideList;
    for I := High(List.Items) downto 0 do
      if List.Items[I].Attribute('r:id') = FSlideIds[FCurrent] then
        RemoveNodes(List.Items, I, 1);
    List.ItemsChanged := True;
    FPackage.RemoveRelation(FPackage.MainName, FSlideIds[FCurrent]);
    Names := nil;
    for Relation in FPackage.RelationsFrom(Name) do
      if not Relation.External then
        case Copy(Relation.Kind, LastDelimiter('/', Relation.Kind) + 1, MaxInt) of
          { Layouts stay for other slides, and links to slides own nothing. }
          'slideLayout', 'slide': ;
          { The notes lead back to the slide, so they would hold themselves. }
          'notesSlide': FPackage.RemovePart(FPackage.Target(Name, Relation.Id));
        else
          Insert(FPackage.Target(Name, Relation.Id), Names, Length(Names));
        end;
    FPackage.RemovePart(Name);
    RemoveUnused(Names);
    FCurrent := Min(FCurrent, FSlides.Count - 2);
    FSelected := nil;
    FHasCaret := False;
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.MoveSlide(FromIndex, ToIndex: Integer);
var
  List, Node: TXmlNode;
  I: Integer;
  Places: array of Integer;
begin
  ToIndex := EnsureRange(ToIndex, 0, FSlides.Count - 1);
  if (FromIndex = ToIndex) or (FromIndex < 0) or (FromIndex >= FSlides.Count) then Exit;
  BeginEdit;
  try
    List := OwnSlideList;
    Places := nil;
    for I := 0 to High(List.Items) do
      if FSlideIds.IndexOf(List.Items[I].Attribute('r:id')) >= 0 then
        Insert(I, Places, Length(Places));
    Node := List.Items[Places[FromIndex]];
    if FromIndex < ToIndex then
      for I := FromIndex to ToIndex - 1 do
        List.Items[Places[I]] := List.Items[Places[I + 1]]
    else
      for I := FromIndex downto ToIndex + 1 do
        List.Items[Places[I]] := List.Items[Places[I - 1]];
    List.Items[Places[ToIndex]] := Node;
    List.ItemsChanged := True;
    FCurrent := ToIndex;
    FSelected := nil;
    FHasCaret := False;
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.SetSlideHidden(Value: Boolean);
begin
  if FSlides.Count = 0 then Exit;
  BeginEdit;
  try
    if Value then
      OwnRoot(FSlides[FCurrent]).SetAttribute('show', '0')
    else
      OwnRoot(FSlides[FCurrent]).RemoveAttribute('show');
  finally
    EndEdit;
  end;
end;

procedure TSlideDocument.SetLayout(const Layout: TSlideLayoutInfo);
var
  Part, Key: string;
  Relation: TWordRelation;
  Taken: TStringList;
  Holder: TXmlNode;
  I: Integer;

  function KeyOf(const Kind, Index: string): string;
  begin
    KeyOf := 'body:' + Index;
    if (Kind = 'title') or (Kind = 'ctrTitle') then
      KeyOf := 'title';
  end;

begin
  if FSlides.Count = 0 then Exit;
  Taken := TStringList.Create;
  BeginEdit;
  try
    with GetPage(FCurrent) do
      for I := 0 to Items.Count - 1 do
        if Items[I].Holder <> '' then
          Taken.Add(KeyOf(Items[I].Holder, Items[I].HolderIndex));
    Part := LayoutPartOf(Layout);
    if Part = '' then Exit;
    for Relation in FPackage.RelationsFrom(FSlides[FCurrent]) do
      if Pos('/slideLayout', Relation.Kind) > 0 then
        FPackage.RemoveRelation(FSlides[FCurrent], Relation.Id);
    FPackage.AddRelation(FSlides[FCurrent], 'slideLayout', Part);
    { What the slide has stays, and it gets the places that it does not have yet. }
    for Holder in LayoutHolders(Part) do
    begin
      Key := KeyOf(Holder.Attribute('type'), Holder.Attribute('idx'));
      if Taken.IndexOf(Key) < 0 then
        AddItem(FEditor.Make(HolderXml(Holder.Attribute('type'), Holder.Attribute('idx'),
          NextShapeId, '')));
    end;
    FSelected := nil;
    FHasCaret := False;
  finally
    EndEdit;
    Taken.Free;
  end;
end;

procedure TSlideDocument.SetBackground(Color: TSlideColor; ForAll: Boolean);
var
  I: Integer;
  Data: TXmlNode;
begin
  if FSlides.Count = 0 then Exit;
  BeginEdit;
  try
    { The place of the tree moves with it. }
    FSelected := nil;
    FHasCaret := False;
    for I := 0 to FSlides.Count - 1 do
      if ForAll or (I = FCurrent) then
      begin
        Data := FEditor.Own(OwnRoot(FSlides[I]), 'p:cSld');
        DropChildren(Data, ['p:bg']);
        if Color = NoColor then Continue;
        InsertNode(Data.Items, 0, FEditor.Make('<p:bg><p:bgPr><a:solidFill>' + ColorXml(Color) +
          '</a:solidFill><a:effectLst/></p:bgPr></p:bg>'));
        Data.ItemsChanged := True;
      end;
  finally
    EndEdit;
  end;
end;

{ Everything grows or shrinks with the slide. }
procedure TSlideDocument.SetSlideSize(AWidth, AHeight: Double);
const
  Smallest = 914400;
  Largest = 51206400;
var
  Size: TXmlNode;
  SX, SY: Double;
  I: Integer;
  Names: TStringArray;
  Name: string;

  procedure Scale(Node: TXmlNode; const First, Second: string);
  begin
    if Node = nil then Exit;
    Node.SetAttribute(First, Whole(EmuOf(Node, First, 0) * SX));
    Node.SetAttribute(Second, Whole(EmuOf(Node, Second, 0) * SY));
  end;

  procedure ScaleItems(const Part: string);
  var
    Tree, Frame: TXmlNode;
    K: Integer;
  begin
    if NodeAt(FPackage.Root(Part), 'p:cSld/p:spTree') = nil then Exit;
    Tree := FEditor.Own(FEditor.Own(OwnRoot(Part), 'p:cSld'), 'p:spTree');
    for K := 0 to High(Tree.Items) do
      if IsItemName(Tree.Items[K].Name) and (FrameNodeOf(Tree.Items[K]) <> nil) then
      begin
        Frame := OwnFrame(FEditor.Own(Tree, K), nil);
        Scale(FEditor.Own(Frame, 'a:off'), 'x', 'y');
        Scale(FEditor.Own(Frame, 'a:ext'), 'cx', 'cy');
      end;
  end;

begin
  if (AWidth < Smallest) or (AHeight < Smallest) or (AWidth > Largest) or (AHeight > Largest) or
    (Round(AWidth) = Round(FWidth)) and (Round(AHeight) = Round(FHeight)) then
    Exit;
  SX := AWidth / FWidth;
  SY := AHeight / FHeight;
  BeginEdit;
  try
    Size := FEditor.Own(OwnRoot(FPackage.MainName), 'p:sldSz');
    if Size = nil then Exit;
    Size.SetAttribute('cx', Whole(AWidth));
    Size.SetAttribute('cy', Whole(AHeight));
    Size.RemoveAttribute('type');
    Names := nil;
    for I := 0 to FSlides.Count - 1 do
      Insert(FSlides[I], Names, Length(Names));
    for I := 0 to High(FPackage.Parts) do
    begin
      Name := FPackage.Parts[I].Name;
      if not FPackage.Parts[I].Removed and ((LayoutNumber(Name) > 0) or
        (Copy(Name, 1, 28) = 'ppt/slideMasters/slideMaster')) then
        Insert(Name, Names, Length(Names));
    end;
    for Name in Names do
      ScaleItems(Name);
  finally
    EndEdit;
  end;
end;

end.
