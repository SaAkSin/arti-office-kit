{ A Word document that can be changed. What is shown is always read from the XML of the file, and
  a change makes new elements only where something is changed, so that everything else goes back
  into the file as it was. From generate.ts, patch.ts, text-patch.ts, section.ts and notes.ts of
  packages/docx-engine, and the commands of apps/docs. }
unit Office.Word.Document;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Office.Drawio.Xml, Office.Word.Types, Office.Word.Styles,
  Office.Word.Numbering, Office.Word.Package, Office.Word.Content;

type
  TWordCell = class;
  TWordTable = class;

  { An element that others are in: the body, a table, a row, a cell and so on. Node is always the
    one that is in the document now. }
  TWordHost = class
  public
    Node: TXmlNode;
    Parent: TWordHost;
    Cell: TWordCell;
  end;

  { A paragraph, or a table }
  TWordBlock = class
  public
    { The number of the paragraph, or of the first one in the table }
    Para: Integer;
    Table: TWordTable;
    destructor Destroy; override;
  end;
  TWordBlocks = array of TWordBlock;

  TWordCell = class
  public
    Host: TWordHost;
    Table: TWordTable;
    Blocks: TWordBlocks;
    Row, Col, Span: Integer;
    { How many rows it goes over, and 0 for a part of the cell above }
    RowSpan: Integer;
    Parts: TWordTableParts;
    destructor Destroy; override;
    { The w:tcPr, or nil }
    function Properties: TXmlNode;
    function FirstPara: Integer;
    function LastPara: Integer;
  end;

  TWordRow = class
  public
    Host: TWordHost;
    Cells: array of TWordCell;
    { Columns that are left out before the first cell }
    Before: Integer;
    destructor Destroy; override;
    { The w:trPr, or nil }
    function Properties: TXmlNode;
    function IsHeader: Boolean;
  end;

  TWordTable = class
  public
    Host: TWordHost;
    { The cell that it is in, or nil }
    Outer: TWordCell;
    Rows: array of TWordRow;
    { The width of the columns in twips }
    Grid: array of Integer;
    ColCount: Integer;
    Style: TWordStyle;
    destructor Destroy; override;
    { The w:tblPr, or nil }
    function Properties: TXmlNode;
    function CellAt(Row, Col: Integer): TWordCell;
  end;

  TWordPlace = record
    { The number of the paragraph in the story, and the byte in its text }
    Para, Offset: Integer;
  end;

  TWordParaRef = record
    Node: TXmlNode;
    Host: TWordHost;
  end;

  TWordStoryKind = (wtBody, wtHeader, wtFooter, wtFootnote, wtEndnote);

  { Text that is read from its start to its end: the body, a header, or a note }
  TWordStory = class
  private
    FHosts: TObjectList;
    FMarkers: array of TWordMarker;
    FHasMarkers: Boolean;
    FRoot: TXmlNode;
    function NewHost(Node: TXmlNode; Parent: TWordHost; Cell: TWordCell): TWordHost;
    procedure ReadBlocks(Host: TWordHost; var Blocks: TWordBlocks; Styles: TWordStyles);
    procedure ReadTable(Host: TWordHost; Block: TWordBlock; Styles: TWordStyles);
    procedure Build(Root: TXmlNode; Styles: TWordStyles);
    procedure Clear;
    function GetCount: Integer;
  public
    Kind: TWordStoryKind;
    PartName: string;
    { Of a note }
    NoteId: string;
    Blocks: TWordBlocks;
    Paras: array of TWordParaRef;
    { The element that the blocks are in }
    Top: TWordHost;
    destructor Destroy; override;
    function Content(Para: Integer): TWordContent;
    function Text(Para: Integer): string;
    function CellOf(Para: Integer): TWordCell;
    property Count: Integer read GetCount;
  end;

  TWordHeaderKind = (whDefault, whFirst, whEven);

  TWordSection = record
    { The paragraph that ends it, or the last one of the body }
    LastPara: Integer;
    { The w:sectPr, or nil }
    Node: TXmlNode;
    Width, Height, Top, Bottom, Left, Right, Header, Footer: Integer;
    { The text does not move down for a tall header. }
    FixedTop, FixedBottom: Boolean;
    Landscape, TitlePage: Boolean;
    { "nextPage", "continuous", "evenPage", "oddPage" or "nextColumn" }
    Start: string;
    Columns: array of Integer;
    Spaces: array of Integer;
    ColumnLine: Boolean;
    { The distance of the lines of a grid, or 0 }
    Grid: Integer;
    { What a letter is wider than its size because of the grid, in twips }
    GridLetter: Integer;
    { -1 when the numbers go on }
    PageStart: Integer;
    PageFormat: string;
    { The parts, empty when there is none }
    Headers, Footers: array[TWordHeaderKind] of string;
    VAlign: string;
    { Lines around the page }
    Borders: TWordBorders;
    BordersFromText: Boolean;
  end;
  TWordSections = array of TWordSection;

  TWordChangeMode = (pcSet, pcMerge, pcRemove);

  { A change of one element of a w:rPr or w:pPr }
  TWordPropChange = record
    Name: string;
    Mode: TWordChangeMode;
    { Names and values. When merging, an empty value takes the attribute away. }
    Attributes: array of string;
  end;
  TWordPropChanges = array of TWordPropChange;

  TWordEditKind = (weOther, weTyping, weDeleting);

  TWordListKind = (wlNone, wlBullet, wlNumber);

  TWordHeading = record
    Para, Level: Integer;
    Text: string;
  end;
  TWordHeadings = array of TWordHeading;

  TWordDocument = class
  private type
    TState = record
      Parts: TWordParts;
      Anchor, Caret: TWordPlace;
      Part, NoteId: string;
      Kind: TWordStoryKind;
    end;
  private
    FAnchor, FCaret: TWordPlace;
    FAuthor: string;
    FBoxes: TObjectList;
    FCompat: Integer;
    FAddsSpaces: Boolean;
    FLookVersion: Int64;
    FDefaultTab: Integer;
    FEditDepth: Integer;
    FEvenOdd: Boolean;
    FLastKind: TWordEditKind;
    FLastPlace: TWordPlace;
    FIsMarked: Boolean;
    FMarkedNode: TXmlNode;
    FMarkedVersion: Int64;
    FNumbering: TWordNumbering;
    FOnChange: TNotifyEvent;
    FPackage: TWordPackage;
    FPending: TWordPropChanges;
    FPool: TXmlPool;
    FReadStyles, FReadNumbers, FReadTheme, FReadSettings: TXmlNode;
    FSaved: TWordParts;
    FSections: TWordSections;
    FSectionRoot: TXmlNode;
    FStep: Int64;
    FStories: TObjectList;
    FStory: TWordStory;
    FStyles: TWordStyles;
    FTrack: Boolean;
    FUndo, FRedo: array of TState;
    FVersion: Int64;
    function GetModified: Boolean;
    procedure ReadSettings;
    procedure Refresh;
    function State: TState;
    procedure Restore(const State: TState);
    procedure Announce;
    { Copies that belong to the change that is being made }
    function OwnHost(Host: TWordHost): TXmlNode;
    function OwnPara(Index: Integer): TXmlNode;
    function OwnProps(Para: TXmlNode): TXmlNode;
    procedure Rebuild;
    { These change a paragraph that belongs to the change already. }
    procedure Touch(Para: TXmlNode; const Path: TWordNodePath);
    procedure SplitRun(Para: TXmlNode; Offset: Integer);
    procedure PlaceFor(Para: TXmlNode; Offset: Integer; out Parent: TXmlNode; out Index: Integer;
      out Path: TWordNodePath);
    procedure InsertRuns(Para: TXmlNode; Offset: Integer; const Nodes: TXmlNodes);
    function TypeInto(Para: TXmlNode; Offset: Integer; const Text: string): Boolean;
    procedure InsertLetters(Para: TXmlNode; Offset: Integer; const Text: string);
    procedure DeleteLetters(Para: TXmlNode; First, Behind: Integer);
    procedure StrikeLetters(Para: TXmlNode; First, Behind: Integer);
    procedure FormatLetters(Para: TXmlNode; First, Behind: Integer;
      const Changes: TWordPropChanges);
    procedure TakeAtom(Para: TXmlNode; const Atom: TWordAtom);
    { The elements of a paragraph behind a place, taken out of it }
    function CutTail(Para: TXmlNode; Offset: Integer): TXmlNodes;
    function RunLook(Para: TXmlNode; Offset: Integer): TXmlNode;
    procedure JoinNext(Index: Integer);
    procedure BreakAt(const At: TWordPlace; Following: TWordStyle);
    procedure Reread;
    function OwnSection(Index: Integer): TXmlNode;
    procedure InBody(out Story: TWordStory);
    procedure DeleteRange(const First, Behind: TWordPlace);
    function ChangeAttributes: TStringArray;
    function NewRevisionId: string;
    function EnsureNumbering: string;
    function NewList(Kind: TWordListKind): string;
    function GetSections: TWordSections;
    function ReadSection(Node: TXmlNode; const Before: TWordSection): TWordSection;
    procedure SetTrack(Value: Boolean);
    procedure SetEvenOdd(Value: Boolean);
    procedure ChangeSettings(const Name: string; Value: Boolean);
    function ResolveInside(Node: TXmlNode; Accept: Boolean): Boolean;
  public
    { Raises EWordFile, EZipError or EXmlError }
    constructor Create(const Bytes: TBytes);
    { With an empty paragraph on A4 }
    constructor CreateNew;
    destructor Destroy; override;
    function Save: TBytes;
    { Remembers this state as the one in the file }
    procedure MarkSaved;

    { Stories }
    function Body: TWordStory;
    { A header or a footer. Nil when there is no such part. }
    function PartStory(Kind: TWordStoryKind; const PartName: string): TWordStory;
    function NoteStory(Kind: TWordStoryKind; const Id: string): TWordStory;
    { The text in a shape of a part, only to be shown. Box is a w:txbxContent. }
    function BoxStory(Box: TXmlNode; const PartName: string): TWordStory;
    { The story with the caret }
    procedure Enter(Story: TWordStory);
    { The header or footer of a section, which is made when there is none }
    function OpenHeader(Section: Integer; Header: Boolean; Kind: TWordHeaderKind): TWordStory;

    { Looks }
    function TablePlace(Cell: TWordCell): TWordTablePlace;
    function ParaLook(Story: TWordStory; Index: Integer): TWordParaResult;
    function Marker(Story: TWordStory; Index: Integer): TWordMarker;
    { The look of the letters that are typed next }
    function CaretLook: TWordRunResult;
    function ParaText(Index: Integer): string;

    { The selection }
    function Place(Para, Offset: Integer): TWordPlace;
    procedure Select(const Anchor, Caret: TWordPlace);
    procedure SelectAll;
    function HasSelection: Boolean;
    function SelectionStart: TWordPlace;
    function SelectionEnd: TWordPlace;
    function SelectedText: string;
    { The next place for the caret, and the one before }
    function NextPlace(const From: TWordPlace; Forward: Boolean): TWordPlace;
    function NextWord(const From: TWordPlace; Forward: Boolean): TWordPlace;
    procedure SelectWordAt(const At: TWordPlace);

    { Changes. All that is done between Begin and End is taken back at once. }
    procedure BeginEdit(Kind: TWordEditKind = weOther);
    procedure EndEdit;
    procedure Undo;
    procedure Redo;
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    { Line feeds begin new paragraphs, tabs are tabs, and #11 is a break of the line. }
    procedure InsertText(const Text: string);
    procedure SplitParagraph;
    { "line", "page" or "column" }
    procedure InsertBreak(const Kind: string);
    procedure DeleteBack(ByWord: Boolean = False);
    procedure DeleteForward(ByWord: Boolean = False);
    procedure DeleteSelection;
    procedure FormatText(const Changes: array of TWordPropChange);
    procedure FormatParas(const Changes: array of TWordPropChange);
    { Bold, italic and so on: turns it off when it is on at the start of the selection }
    procedure ToggleText(Prop: TWordRunProp);
    procedure ClearFormat;
    procedure SetStyle(const Id: string);
    { A style that Word knows and the document does not have yet. Empty when there is none. }
    function EnsureStyle(const Id: string): string;
    procedure SetList(Kind: TWordListKind);
    function ListKind: TWordListKind;
    procedure ChangeLevel(By: Integer);
    procedure InsertLink(const Address, Text: string);
    procedure RemoveLink;
    { The address of the link at a place, or "#name" for a place in the document }
    function LinkAt(const At: TWordPlace): string;
    { A number that changes with the page: PAGE or NUMPAGES }
    procedure InsertField(const Name: string);
    procedure InsertPicture(const Data: TBytes; const Extension: string; Width, Height: Double);
    { The drawing right behind a place, or nil }
    function DrawingAt(const At: TWordPlace): TXmlNode;
    procedure ResizeDrawing(const At: TWordPlace; Width, Height: Double);
    { Blocks that are made from XML, before the paragraph with the caret }
    procedure InsertBlock(const Xml: string);
    function BookmarkPlace(const Name: string; out At: TWordPlace): Boolean;

    { Sections }
    function SectionOf(Para: Integer): Integer;
    { Changes the elements of the w:sectPr of these sections. -1 for all of them. }
    procedure FormatSection(Index: Integer; const Changes: array of TWordPropChange);
    procedure InsertSectionBreak(const Start: string);

    { Search. Returns False when the text is not there. Goes on at the start. }
    function FindText(const Text: string; const From: TWordPlace; MatchCase: Boolean;
      out First, Behind: TWordPlace; Backwards: Boolean = False): Boolean;
    function CountText(const Text: string; MatchCase: Boolean): Integer;
    function ReplaceAll(const Text, Replacement: string; MatchCase: Boolean): Integer;
    function Headings: TWordHeadings;

    { Changes that others can see }
    function HasChanges: Boolean;
    procedure ResolveSelected(Accept: Boolean);
    procedure ResolveAll(Accept: Boolean);

    { Copies with their look, for this document only }
    function CopyBlocks: string;
    procedure PasteBlocks(const Xml: string);

    { For who changes tables }
    function OwnNode(Host: TWordHost): TXmlNode;
    procedure Renew;
    function Parse(const Xml: string): TXmlNode;
    procedure PutProp(Props, Node: TXmlNode; const Order: array of string);
    procedure ChangeProp(Props: TXmlNode; const Change: TWordPropChange;
      const Order: array of string);
    function PropsOf(Node: TXmlNode; const Name: string): TXmlNode;
    function CopyTree(Node: TXmlNode): TXmlNode;

    property Anchor: TWordPlace read FAnchor;
    property Author: string read FAuthor write FAuthor;
    property Caret: TWordPlace read FCaret;
    { The version of Word that the file is laid out for: 15 for new ones }
    property Compat: Integer read FCompat;
    { The space behind a paragraph and the one before the next are added up. }
    property AddsSpaces: Boolean read FAddsSpaces;
    { Another number when styles or lists have changed }
    property LookVersion: Int64 read FLookVersion;
    property DefaultTab: Integer read FDefaultTab;
    { Other headers on even pages }
    property EvenOdd: Boolean read FEvenOdd write SetEvenOdd;
    property Modified: Boolean read GetModified;
    property Numbering: TWordNumbering read FNumbering;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
    property Package: TWordPackage read FPackage;
    property Pool: TXmlPool read FPool;
    property Sections: TWordSections read GetSections;
    property Story: TWordStory read FStory;
    property Styles: TWordStyles read FStyles;
    { New text and what is deleted is marked for others. }
    property Track: Boolean read FTrack write SetTrack;
    { Another number after every change }
    property Version: Int64 read FVersion;
  end;

function WordPlace(Para, Offset: Integer): TWordPlace;
function ComparePlaces(const A, B: TWordPlace): Integer;
{ An element with these attributes, or without any }
function SetProp(const Name: string; const Attributes: array of string): TWordPropChange;
{ These attributes on top of those that are there }
function MergeProp(const Name: string; const Attributes: array of string): TWordPropChange;
function DropProp(const Name: string): TWordPropChange;
function SwitchProp(const Name: string; Value: Boolean): TWordPropChange;

implementation

uses
  Math, StrUtils, Office.Sheet.Xml, Office.Word.Blank;

const
  UndoSteps = 200;

function WordPlace(Para, Offset: Integer): TWordPlace;
begin
  Result.Para := Para;
  Result.Offset := Offset;
end;

function ComparePlaces(const A, B: TWordPlace): Integer;
begin
  Result := A.Para - B.Para;
  if Result = 0 then
    Result := A.Offset - B.Offset;
end;

function PropChange(const Name: string; Mode: TWordChangeMode;
  const Attributes: array of string): TWordPropChange;
var
  I: Integer;
begin
  Result.Name := Name;
  Result.Mode := Mode;
  Result.Attributes := nil;
  SetLength(Result.Attributes, Length(Attributes));
  for I := 0 to High(Attributes) do
    Result.Attributes[I] := Attributes[I];
end;

function SetProp(const Name: string; const Attributes: array of string): TWordPropChange;
begin
  Result := PropChange(Name, pcSet, Attributes);
end;

function MergeProp(const Name: string; const Attributes: array of string): TWordPropChange;
begin
  Result := PropChange(Name, pcMerge, Attributes);
end;

function DropProp(const Name: string): TWordPropChange;
begin
  Result := PropChange(Name, pcRemove, []);
end;

function SwitchProp(const Name: string; Value: Boolean): TWordPropChange;
begin
  if Value then
    Result := SetProp(Name, [])
  else
    Result := SetProp(Name, ['w:val', '0']);
end;

function ListOfChanges(const Changes: array of TWordPropChange): TWordPropChanges;
var
  I: Integer;
begin
  Result := nil;
  SetLength(Result, Length(Changes));
  for I := 0 to High(Changes) do
    Result[I] := Changes[I];
end;

{ TWordBlock, TWordCell, TWordRow, TWordTable }

destructor TWordBlock.Destroy;
begin
  Table.Free;
  inherited;
end;

destructor TWordCell.Destroy;
var
  Block: TWordBlock;
begin
  for Block in Blocks do
    Block.Free;
  inherited;
end;

function TWordCell.Properties: TXmlNode;
begin
  Result := Host.Node.Child('w:tcPr');
end;

function TWordCell.FirstPara: Integer;
begin
  Result := -1;
  if Blocks <> nil then
    Result := Blocks[0].Para;
end;

function TWordCell.LastPara: Integer;
var
  Block: TWordBlock;
  Row: TWordRow;
begin
  Result := -1;
  if Blocks = nil then Exit;
  Block := Blocks[High(Blocks)];
  Result := Block.Para;
  if (Block.Table <> nil) and (Block.Table.Rows <> nil) then
  begin
    Row := Block.Table.Rows[High(Block.Table.Rows)];
    if Row.Cells <> nil then
      Result := Row.Cells[High(Row.Cells)].LastPara;
  end;
end;

destructor TWordRow.Destroy;
var
  Cell: TWordCell;
begin
  for Cell in Cells do
    Cell.Free;
  inherited;
end;

function TWordRow.Properties: TXmlNode;
begin
  Result := Host.Node.Child('w:trPr');
end;

function TWordRow.IsHeader: Boolean;
begin
  if not SwitchOf(Properties, 'w:tblHeader', Result) then
    Result := False;
end;

destructor TWordTable.Destroy;
var
  Row: TWordRow;
begin
  for Row in Rows do
    Row.Free;
  inherited;
end;

function TWordTable.Properties: TXmlNode;
begin
  Result := Host.Node.Child('w:tblPr');
end;

function TWordTable.CellAt(Row, Col: Integer): TWordCell;
begin
  if (Row >= 0) and (Row <= High(Rows)) then
    for Result in Rows[Row].Cells do
      if (Result.Col <= Col) and (Col < Result.Col + Result.Span) then
        Exit;
  Result := nil;
end;

{ TWordStory }

destructor TWordStory.Destroy;
begin
  Clear;
  FHosts.Free;
  inherited;
end;

procedure TWordStory.Clear;
var
  Block: TWordBlock;
begin
  for Block in Blocks do
    Block.Free;
  Blocks := nil;
  Paras := nil;
  FMarkers := nil;
  FHasMarkers := False;
  FreeAndNil(FHosts);
  Top := nil;
end;

function TWordStory.GetCount: Integer;
begin
  Result := Length(Paras);
end;

function TWordStory.Content(Para: Integer): TWordContent;
begin
  Result := ContentOf(Paras[Para].Node);
end;

function TWordStory.Text(Para: Integer): string;
begin
  Result := ContentOf(Paras[Para].Node).Text;
end;

function TWordStory.CellOf(Para: Integer): TWordCell;
begin
  Result := Paras[Para].Host.Cell;
end;

function TWordStory.NewHost(Node: TXmlNode; Parent: TWordHost; Cell: TWordCell): TWordHost;
begin
  Result := TWordHost.Create;
  FHosts.Add(Result);
  Result.Node := Node;
  Result.Parent := Parent;
  Result.Cell := Cell;
end;

procedure TWordStory.Build(Root: TXmlNode; Styles: TWordStyles);
var
  Host: TWordHost;
  Node, Item: TXmlNode;
begin
  Clear;
  FRoot := Root;
  FHosts := TObjectList.Create(True);
  if Root = nil then Exit;
  Host := NewHost(Root, nil, nil);
  Node := nil;
  if Kind = wtBody then
    Node := Root.Child('w:body')
  else if Kind in [wtFootnote, wtEndnote] then
  begin
    for Item in Root.Items do
      if ((Item.Name = 'w:footnote') or (Item.Name = 'w:endnote')) and
        (Item.Attribute('w:id') = NoteId) then
        Node := Item;
  end
  else
    Node := Root;
  if Node = nil then Exit;
  if Node <> Root then
    Host := NewHost(Node, Host, nil);
  Top := Host;
  ReadBlocks(Host, Blocks, Styles);
end;

procedure TWordStory.ReadBlocks(Host: TWordHost; var Blocks: TWordBlocks; Styles: TWordStyles);
const
  Around: array[0..5] of string = ('w:sdt', 'w:sdtContent', 'w:customXml', 'w:ins', 'w:moveTo',
    'w:smartTag');
var
  Item: TXmlNode;
  Block: TWordBlock;
  Name: string;

  procedure Add;
  begin
    Block := TWordBlock.Create;
    SetLength(Blocks, Length(Blocks) + 1);
    Blocks[High(Blocks)] := Block;
    Block.Para := Length(Paras);
  end;

begin
  for Item in Host.Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    if Item.Name = 'w:p' then
    begin
      Add;
      SetLength(Paras, Length(Paras) + 1);
      Paras[High(Paras)].Node := Item;
      Paras[High(Paras)].Host := Host;
    end
    else if Item.Name = 'w:tbl' then
    begin
      Add;
      ReadTable(NewHost(Item, Host, Host.Cell), Block, Styles);
    end
    else
      for Name in Around do
        if Item.Name = Name then
          ReadBlocks(NewHost(Item, Host, Host.Cell), Blocks, Styles);
  end;
end;

procedure TWordStory.ReadTable(Host: TWordHost; Block: TWordBlock; Styles: TWordStyles);
var
  Table: TWordTable;
  Look: TXmlNode;
  Bits: Integer;
  FirstRow, LastRow, FirstCol, LastCol, BandRows, BandCols: Boolean;
  I, J, K, Band, ColBand: Integer;
  Item: TXmlNode;
  Cell, Above: TWordCell;

  function Flag(const Name: string; Bit: Integer; Default: Boolean): Boolean;
  begin
    if (Look <> nil) and Look.Has(Name) then
      Exit(IsOnText(Look.Attribute(Name)));
    if Bits >= 0 then
      Exit(Bits and Bit <> 0);
    Result := Default;
  end;

  procedure ReadCell(Row: TWordRow; Host: TWordHost; var Col: Integer);
  var
    Cell: TWordCell;
  begin
    Cell := TWordCell.Create;
    SetLength(Row.Cells, Length(Row.Cells) + 1);
    Row.Cells[High(Row.Cells)] := Cell;
    Cell.Table := Table;
    Cell.Host := Host;
    Host.Cell := Cell;
    Cell.Row := High(Table.Rows);
    Cell.Col := Col;
    Cell.Span := EnsureRange(WholeOf(ValOf(Cell.Properties, 'w:gridSpan'), 1), 1, 63);
    Cell.RowSpan := 1;
    Inc(Col, Cell.Span);
    ReadBlocks(Host, Cell.Blocks, Styles);
  end;

  { Rows and cells can be inside of other elements. }
  procedure ReadCells(Row: TWordRow; Host: TWordHost; var Col: Integer);
  var
    Item: TXmlNode;
  begin
    for Item in Host.Node.Items do
      if Item.Name = 'w:tc' then
        ReadCell(Row, NewHost(Item, Host, nil), Col)
      else if (Item.Name = 'w:sdt') or (Item.Name = 'w:sdtContent') or
        (Item.Name = 'w:customXml') then
        ReadCells(Row, NewHost(Item, Host, Host.Cell), Col);
  end;

  procedure ReadRows(Host: TWordHost);
  var
    Item: TXmlNode;
    Row: TWordRow;
    Col: Integer;
  begin
    for Item in Host.Node.Items do
      if Item.Name = 'w:tr' then
      begin
        Row := TWordRow.Create;
        SetLength(Table.Rows, Length(Table.Rows) + 1);
        Table.Rows[High(Table.Rows)] := Row;
        Row.Host := NewHost(Item, Host, Host.Cell);
        Row.Before := EnsureRange(WholeOf(ValOf(Row.Properties, 'w:gridBefore'), 0), 0, 63);
        Col := Row.Before;
        ReadCells(Row, Row.Host, Col);
        Table.ColCount := Max(Table.ColCount, Col);
      end
      else if (Item.Name = 'w:sdt') or (Item.Name = 'w:sdtContent') or
        (Item.Name = 'w:customXml') then
        ReadRows(NewHost(Item, Host, Host.Cell));
  end;

  function Continues(Cell: TWordCell): Boolean;
  var
    Merge: TXmlNode;
  begin
    Merge := ChildOf(Cell.Properties, 'w:vMerge');
    Result := (Merge <> nil) and (Merge.Attribute('w:val', 'continue') = 'continue');
  end;

begin
  Table := TWordTable.Create;
  Block.Table := Table;
  Table.Host := Host;
  Table.Outer := Host.Cell;
  ReadRows(Host);
  Item := Host.Node.Child('w:tblGrid');
  if Item <> nil then
    for Look in Item.Items do
      if Look.Name = 'w:gridCol' then
      begin
        SetLength(Table.Grid, Length(Table.Grid) + 1);
        Table.Grid[High(Table.Grid)] := Max(0, WholeOf(Look.Attribute('w:w'), 0));
      end;
  Table.ColCount := Max(Table.ColCount, Length(Table.Grid));
  for I := 0 to High(Table.Rows) do
    for Cell in Table.Rows[I].Cells do
      if (I > 0) and Continues(Cell) then
      begin
        { The cell above that it belongs to }
        J := I - 1;
        Above := Table.CellAt(J, Cell.Col);
        while (Above <> nil) and (Above.RowSpan = 0) and (J > 0) do
        begin
          Dec(J);
          Above := Table.CellAt(J, Cell.Col);
        end;
        if (Above <> nil) and (Above.Col = Cell.Col) then
        begin
          Cell.RowSpan := 0;
          Above.RowSpan := I - J + 1;
        end;
      end;
  Table.Style := Styles.Find(ValOf(Table.Properties, 'w:tblStyle'));
  if (Table.Style <> nil) and (Table.Style.Kind <> wsTable) then
    Table.Style := nil;
  if Table.Style = nil then
    Table.Style := Styles.DefaultStyle(wsTable);
  if Table.Style = nil then Exit;
  Look := ChildOf(Table.Properties, 'w:tblLook');
  Bits := -1;
  if Look <> nil then
    Bits := StrToIntDef('$' + Look.Attribute('w:val'), -1);
  FirstRow := Flag('w:firstRow', $20, True);
  LastRow := Flag('w:lastRow', $40, False);
  FirstCol := Flag('w:firstColumn', $80, True);
  LastCol := Flag('w:lastColumn', $100, False);
  BandRows := not Flag('w:noHBand', $200, False);
  BandCols := not Flag('w:noVBand', $400, True);
  Band := BandSizeOf(Table.Properties);
  if Band = 0 then
    Band := Max(1, Table.Style.BandSize);
  ColBand := Max(1, Table.Style.ColBandSize);
  for I := 0 to High(Table.Rows) do
    for Cell in Table.Rows[I].Cells do
    begin
      if FirstRow and (I = 0) then
        Include(Cell.Parts, wtpFirstRow)
      else if LastRow and (I = High(Table.Rows)) then
        Include(Cell.Parts, wtpLastRow);
      if FirstCol and (Cell.Col = 0) then
        Include(Cell.Parts, wtpFirstCol);
      if LastCol and (Cell.Col + Cell.Span = Table.ColCount) then
        Include(Cell.Parts, wtpLastCol);
      if BandRows then
      begin
        K := I - Ord(FirstRow);
        if K >= 0 then
          if K div Band mod 2 = 0 then
            Include(Cell.Parts, wtpBand1Horz)
          else
            Include(Cell.Parts, wtpBand2Horz);
      end;
      if BandCols then
      begin
        K := Cell.Col - Ord(FirstCol);
        if K >= 0 then
          if K div ColBand mod 2 = 0 then
            Include(Cell.Parts, wtpBand1Vert)
          else
            Include(Cell.Parts, wtpBand2Vert);
      end;
      if [wtpFirstRow, wtpFirstCol] <= Cell.Parts then
        Include(Cell.Parts, wtpNwCell);
      if [wtpFirstRow, wtpLastCol] <= Cell.Parts then
        Include(Cell.Parts, wtpNeCell);
      if [wtpLastRow, wtpFirstCol] <= Cell.Parts then
        Include(Cell.Parts, wtpSwCell);
      if [wtpLastRow, wtpLastCol] <= Cell.Parts then
        Include(Cell.Parts, wtpSeCell);
    end;
end;

{ TWordDocument: opening and saving }

constructor TWordDocument.Create(const Bytes: TBytes);
begin
  inherited Create;
  FAuthor := 'ieumoffice';
  FPool := TXmlPool.Create;
  FStories := TObjectList.Create(True);
  FBoxes := TObjectList.Create(True);
  FStep := 1;
  FVersion := 1;
  FPackage := TWordPackage.Create(Bytes, FPool);
  FReadStyles := FPool.NewElement('none', []);
  FReadNumbers := FReadStyles;
  FReadSettings := FReadStyles;
  ReadSettings;
  FStory := Body;
  if FStory.Count = 0 then
  begin
    { There is always a paragraph to write in. }
    InsertNode(OwnHost(FStory.Top).Items, 0, FPool.NewElement('w:p', []));
    Rebuild;
  end;
  MarkSaved;
end;

constructor TWordDocument.CreateNew;
begin
  Create(BlankWord(Now));
end;

destructor TWordDocument.Destroy;
begin
  FStories.Free;
  FBoxes.Free;
  FNumbering.Free;
  FStyles.Free;
  FPackage.Free;
  FPool.Free;
  inherited;
end;

function TWordDocument.Save: TBytes;
begin
  Result := FPackage.Save(Now);
end;

procedure TWordDocument.MarkSaved;
begin
  FSaved := Copy(FPackage.Parts);
  FLastKind := weOther;
end;

function TWordDocument.GetModified: Boolean;
var
  I: Integer;
begin
  Result := Length(FSaved) <> Length(FPackage.Parts);
  if not Result then
    for I := 0 to High(FSaved) do
      if FPackage.Parts[I].Changed and (FPackage.Parts[I].Root <> FSaved[I].Root) then
        Exit(True)
      else if FPackage.Parts[I].Changed <> FSaved[I].Changed then
        Exit(True);
end;

{ The theme, the styles and the lists are read again only when they were changed. }
procedure TWordDocument.ReadSettings;
var
  Styles, Numbers, Settings, Item: TXmlNode;
  Value: Boolean;

  function PartRoot(const Kind: string): TXmlNode;
  begin
    try
      Result := FPackage.Root(FPackage.RelatedPart(FPackage.MainName, Kind));
    except
      { A document can be read without this part. }
      on EXmlError do
        Result := nil;
    end;
  end;

begin
  Styles := PartRoot('styles');
  Settings := PartRoot('settings');
  Numbers := PartRoot('numbering');
  if (Styles <> FReadStyles) or (Settings <> FReadSettings) or (FStyles = nil) then
  begin
    FreeAndNil(FStyles);
    FStyles := TWordStyles.Create(Styles, PartRoot('theme'), Settings);
    FReadStyles := Styles;
    FReadSettings := Settings;
    FReadNumbers := FPool.NewElement('none', []);
    FDefaultTab := WholeOf(ValOf(Settings, 'w:defaultTabStop'), 720);
    FEvenOdd := SwitchOf(Settings, 'w:evenAndOddHeaders', Value) and Value;
    FTrack := SwitchOf(Settings, 'w:trackRevisions', Value) and Value;
    FAddsSpaces := SwitchOf(ChildOf(Settings, 'w:compat'),
      'w:doNotUseHTMLParagraphAutoSpacing', Value) and Value;
    FCompat := 12;
    if ChildOf(Settings, 'w:compat') <> nil then
      for Item in Settings.Child('w:compat').Items do
        if (Item.Name = 'w:compatSetting') and
          (Item.Attribute('w:name') = 'compatibilityMode') then
          FCompat := WholeOf(Item.Attribute('w:val'), 12);
    FStories.Clear;
    FBoxes.Clear;
    Inc(FLookVersion);
  end;
  if Numbers <> FReadNumbers then
  begin
    FreeAndNil(FNumbering);
    FNumbering := TWordNumbering.Create(Numbers, FStyles);
    FReadNumbers := Numbers;
    Inc(FLookVersion);
  end;
end;

{ Stories }

function TWordDocument.PartStory(Kind: TWordStoryKind; const PartName: string): TWordStory;
var
  I: Integer;
  Root: TXmlNode;
begin
  Root := FPackage.Root(PartName);
  if Root = nil then
    Exit(nil);
  for I := 0 to FStories.Count - 1 do
  begin
    Result := TWordStory(FStories[I]);
    if (Result.PartName = PartName) and (Result.NoteId = '') then
    begin
      if Result.FRoot <> Root then
        Result.Build(Root, FStyles);
      Exit;
    end;
  end;
  Result := TWordStory.Create;
  FStories.Add(Result);
  Result.Kind := Kind;
  Result.PartName := PartName;
  Result.Build(Root, FStyles);
end;

function TWordDocument.NoteStory(Kind: TWordStoryKind; const Id: string): TWordStory;
var
  I: Integer;
  Root: TXmlNode;
  Name: string;
begin
  if Kind = wtFootnote then
    Name := FPackage.RelatedPart(FPackage.MainName, 'footnotes')
  else
    Name := FPackage.RelatedPart(FPackage.MainName, 'endnotes');
  Root := FPackage.Root(Name);
  if Root = nil then
    Exit(nil);
  Result := nil;
  for I := 0 to FStories.Count - 1 do
    if (TWordStory(FStories[I]).PartName = Name) and (TWordStory(FStories[I]).NoteId = Id) then
      Result := TWordStory(FStories[I]);
  if Result = nil then
  begin
    Result := TWordStory.Create;
    FStories.Add(Result);
    Result.Kind := Kind;
    Result.PartName := Name;
    Result.NoteId := Id;
  end;
  if (Result.FRoot <> Root) or (Result.Top = nil) then
    Result.Build(Root, FStyles);
  if Result.Count = 0 then
    Result := nil;
end;

function TWordDocument.BoxStory(Box: TXmlNode; const PartName: string): TWordStory;
var
  I: Integer;
begin
  for I := 0 to FBoxes.Count - 1 do
  begin
    Result := TWordStory(FBoxes[I]);
    if Result.FRoot = Box then Exit;
  end;
  Result := TWordStory.Create;
  FBoxes.Add(Result);
  Result.Kind := wtHeader;
  Result.PartName := PartName;
  Result.Build(Box, FStyles);
end;

function TWordDocument.Body: TWordStory;
begin
  Result := PartStory(wtBody, FPackage.MainName);
end;

procedure TWordDocument.Enter(Story: TWordStory);
begin
  if (Story = nil) or (Story.Count = 0) or (Story = FStory) then Exit;
  FStory := Story;
  FAnchor := WordPlace(0, 0);
  FCaret := FAnchor;
  FPending := nil;
  FLastKind := weOther;
  Announce;
end;

{ Looks }

function TWordDocument.TablePlace(Cell: TWordCell): TWordTablePlace;
begin
  Result := NoTable;
  if Cell = nil then Exit;
  Result.Style := Cell.Table.Style;
  Result.Parts := Cell.Parts;
end;

function TWordDocument.ParaLook(Story: TWordStory; Index: Integer): TWordParaResult;
var
  PPr: TXmlNode;
  NumId: string;
  Level: Integer;
  List: TWordLevel;
  Look: TWordParaLook;
begin
  PPr := Story.Content(Index).PPr;
  FStyles.ListOf(PPr, FStyles.ParaStyle(PPr), NumId, Level);
  Look := Default(TWordParaLook);
  if NumId <> '' then
  begin
    List := FNumbering.LevelOf(NumId, Level);
    if List <> nil then
      Look := List.Para
  end;
  Result := FStyles.ResolvePara(PPr, TablePlace(Story.CellOf(Index)), Look);
  if FNumbering.LevelOf(Result.NumId, Result.NumLevel) = nil then
    Result.NumId := '';
end;

function TWordDocument.Marker(Story: TWordStory; Index: Integer): TWordMarker;
var
  I, Level: Integer;
  NumId: string;
  PPr: TXmlNode;
begin
  if not Story.FHasMarkers then
  begin
    SetLength(Story.FMarkers, Story.Count);
    FNumbering.Restart;
    for I := 0 to Story.Count - 1 do
    begin
      PPr := Story.Paras[I].Node.Child('w:pPr');
      FStyles.ListOf(PPr, FStyles.ParaStyle(PPr), NumId, Level);
      Story.FMarkers[I] := Default(TWordMarker);
      if NumId <> '' then
        Story.FMarkers[I] := FNumbering.Next(NumId, Level,
          ChildOf(ChildOf(PPr, 'w:rPr'), 'w:del') <> nil);
    end;
    Story.FHasMarkers := True;
  end;
  Result := Story.FMarkers[Index];
end;

{ The w:rPr that letters at this place have. Nil when they have none. }
function TWordDocument.RunLook(Para: TXmlNode; Offset: Integer): TXmlNode;
var
  Content: TWordContent;
  Index: Integer;
begin
  Content := ContentOf(Para);
  Index := Content.PieceBefore(Offset);
  while (Index > 0) and (Content.Pieces[Index].Run = nil) do
    Dec(Index);
  if (Index >= 0) and (Content.Pieces[Index].Run <> nil) then
    Result := Content.Pieces[Index].Run.Child('w:rPr')
  else
    Result := ChildOf(Content.PPr, 'w:rPr');
end;

function TWordDocument.CaretLook: TWordRunResult;
var
  At: TWordPlace;
  RPr: TXmlNode;
  Change: TWordPropChange;
begin
  At := SelectionStart;
  if HasSelection then
    { The first letter that is selected }
    At := NextPlace(At, True);
  RPr := RunLook(FStory.Paras[At.Para].Node, At.Offset);
  if FPending <> nil then
  begin
    if RPr = nil then
      RPr := FPool.NewElement('w:rPr', [])
    else
      RPr := CopyTree(RPr);
    for Change in FPending do
      ChangeProp(RPr, Change, RPrOrder);
  end;
  Result := FStyles.ResolveRun(RPr, ParaLook(FStory, At.Para),
    TablePlace(FStory.CellOf(At.Para)));
end;

function TWordDocument.ParaText(Index: Integer): string;
begin
  Result := FStory.Text(Index);
end;

{ The selection }

function TWordDocument.Place(Para, Offset: Integer): TWordPlace;
var
  Text: string;
begin
  Result.Para := EnsureRange(Para, 0, FStory.Count - 1);
  Text := FStory.Text(Result.Para);
  Result.Offset := EnsureRange(Offset, 0, Length(Text));
  if Para > Result.Para then
    Result.Offset := Length(Text);
  while (Result.Offset > 0) and (Result.Offset < Length(Text)) and
    (Ord(Text[Result.Offset + 1]) and $C0 = $80) do
    Dec(Result.Offset);
end;

procedure TWordDocument.Select(const Anchor, Caret: TWordPlace);
var
  First, Last: TWordPlace;
begin
  First := Place(Anchor.Para, Anchor.Offset);
  Last := Place(Caret.Para, Caret.Offset);
  if (ComparePlaces(First, FAnchor) = 0) and (ComparePlaces(Last, FCaret) = 0) then Exit;
  FAnchor := First;
  FCaret := Last;
  FPending := nil;
  if FEditDepth = 0 then
    Announce;
end;

procedure TWordDocument.SelectAll;
begin
  Select(WordPlace(0, 0), WordPlace(MaxInt, 0));
end;

function TWordDocument.HasSelection: Boolean;
begin
  Result := ComparePlaces(FAnchor, FCaret) <> 0;
end;

function TWordDocument.SelectionStart: TWordPlace;
begin
  Result := FAnchor;
  if ComparePlaces(FCaret, FAnchor) < 0 then
    Result := FCaret;
end;

function TWordDocument.SelectionEnd: TWordPlace;
begin
  Result := FCaret;
  if ComparePlaces(FCaret, FAnchor) < 0 then
    Result := FAnchor;
end;

{ Things between the letters leave no sign in plain text, but breaks do. }
function PlainText(const Content: TWordContent; First, Behind: Integer): string;
var
  Piece: TWordPiece;
  A, B: Integer;
begin
  Result := '';
  for Piece in Content.Pieces do
  begin
    A := Max(First, Piece.Start);
    B := Min(Behind, Piece.Start + Piece.Count);
    if (A >= B) or (Piece.Change = wcgDeleted) then Continue;
    case Piece.Kind of
      wkText: Result := Result + StringReplace(Copy(Content.Text, A + 1, B - A), #$C2#$AD, '',
        [rfReplaceAll]);
      wkTab: Result := Result + #9;
      wkBreak, wkPageBreak, wkColumnBreak: Result := Result + #10;
    else
      Result := Result + Piece.Show;
    end;
  end;
end;

function TWordDocument.SelectedText: string;
var
  First, Behind: TWordPlace;
  I, A, B: Integer;
  Cell, Last: TWordCell;
begin
  Result := '';
  First := SelectionStart;
  Behind := SelectionEnd;
  Last := nil;
  for I := First.Para to Behind.Para do
  begin
    Cell := FStory.CellOf(I);
    if I > First.Para then
      { Cells next to each other are divided by tabs, as spreadsheets take them. }
      if (Cell <> nil) and (Last <> nil) and (Cell <> Last) and (Cell.Table = Last.Table) and
        (Cell.Row = Last.Row) then
        Result := Result + #9
      else
        Result := Result + #10;
    Last := Cell;
    A := 0;
    B := MaxInt;
    if I = First.Para then
      A := First.Offset;
    if I = Behind.Para then
      B := Behind.Offset;
    Result := Result + PlainText(FStory.Content(I), A, B);
  end;
end;

function IsCombining(Code: LongWord): Boolean;
begin
  Result := (Code >= $0300) and (Code <= $036F) or (Code = $200D) or
    (Code >= $FE00) and (Code <= $FE0F) or (Code >= $1F3FB) and (Code <= $1F3FF) or
    (Code >= $1160) and (Code <= $11FF);
end;

function TWordDocument.NextPlace(const From: TWordPlace; Forward: Boolean): TWordPlace;
var
  Text: string;
begin
  Result := From;
  Text := FStory.Text(From.Para);
  if Forward then
  begin
    if From.Offset >= Length(Text) then
    begin
      if From.Para < FStory.Count - 1 then
        Result := WordPlace(From.Para + 1, 0);
      Exit;
    end;
    Inc(Result.Offset, CharLength(Text, Result.Offset + 1));
    while (Result.Offset < Length(Text)) and IsCombining(CodePointAt(Text, Result.Offset + 1)) do
      Inc(Result.Offset, CharLength(Text, Result.Offset + 1));
    Exit;
  end;
  if From.Offset = 0 then
  begin
    if From.Para > 0 then
      Result := Place(From.Para - 1, MaxInt);
    Exit;
  end;
  repeat
    repeat
      Dec(Result.Offset);
    until (Result.Offset = 0) or (Ord(Text[Result.Offset + 1]) and $C0 <> $80);
  until (Result.Offset = 0) or not IsCombining(CodePointAt(Text, Result.Offset + 1));
end;

{ 0 for blanks, 1 for letters and digits, 2 for the rest }
function LetterKind(Code: LongWord): Integer;
begin
  if (Code <= $20) or (Code = $A0) or (Code = $3000) then
    Result := 0
  else if (Code < $80) and not (Chr(Code) in ['0'..'9', 'A'..'Z', 'a'..'z', '_']) or
    (Code >= $2010) and (Code <= $206F) or (Code >= $3001) and (Code <= $301F) or
    (Code >= $FF00) and (Code <= $FF0F) or (Code = $FFFC) then
    Result := 2
  else
    Result := 1;
end;

function TWordDocument.NextWord(const From: TWordPlace; Forward: Boolean): TWordPlace;
var
  Text: string;
  Next: TWordPlace;
  Kind: Integer;

  function KindAt(const At: TWordPlace): Integer;
  begin
    Result := LetterKind(CodePointAt(Text, At.Offset + 1));
  end;

begin
  Text := FStory.Text(From.Para);
  Result := NextPlace(From, Forward);
  if Result.Para <> From.Para then Exit;
  if Forward then
  begin
    Result := From;
    Kind := KindAt(Result);
    while (Result.Offset < Length(Text)) and (KindAt(Result) = Kind) and (Kind <> 0) do
      Result := NextPlace(Result, True);
    while (Result.Offset < Length(Text)) and (KindAt(Result) = 0) do
      Result := NextPlace(Result, True);
    Exit;
  end;
  while (Result.Offset > 0) and (KindAt(Result) = 0) do
    Result := NextPlace(Result, False);
  Kind := KindAt(Result);
  while Result.Offset > 0 do
  begin
    Next := NextPlace(Result, False);
    if KindAt(Next) <> Kind then Break;
    Result := Next;
  end;
end;

procedure TWordDocument.SelectWordAt(const At: TWordPlace);
var
  Text: string;
  First, Behind, Next: TWordPlace;
  Kind: Integer;
begin
  Text := FStory.Text(At.Para);
  First := Place(At.Para, At.Offset);
  if (First.Offset = Length(Text)) and (First.Offset > 0) then
    First := NextPlace(First, False);
  Behind := First;
  Kind := LetterKind(CodePointAt(Text, First.Offset + 1));
  while (Behind.Offset < Length(Text)) and
    (LetterKind(CodePointAt(Text, Behind.Offset + 1)) = Kind) do
    Behind := NextPlace(Behind, True);
  while First.Offset > 0 do
  begin
    Next := NextPlace(First, False);
    if LetterKind(CodePointAt(Text, Next.Offset + 1)) <> Kind then Break;
    First := Next;
  end;
  Select(First, Behind);
end;

{ Changes }

function TWordDocument.State: TState;
begin
  Result.Parts := Copy(FPackage.Parts);
  Result.Anchor := FAnchor;
  Result.Caret := FCaret;
  Result.Part := FStory.PartName;
  Result.NoteId := FStory.NoteId;
  Result.Kind := FStory.Kind;
end;

procedure TWordDocument.Announce;
begin
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TWordDocument.Refresh;
begin
  Inc(FVersion);
  FSectionRoot := nil;
end;

procedure TWordDocument.Restore(const State: TState);
begin
  FPackage.Parts := Copy(State.Parts);
  Inc(FStep);
  ReadSettings;
  if State.NoteId <> '' then
    FStory := NoteStory(State.Kind, State.NoteId)
  else
    FStory := PartStory(State.Kind, State.Part);
  if FStory = nil then
    FStory := Body;
  FAnchor := Place(State.Anchor.Para, State.Anchor.Offset);
  FCaret := Place(State.Caret.Para, State.Caret.Offset);
  FPending := nil;
  FLastKind := weOther;
  Refresh;
  Announce;
end;

procedure TWordDocument.BeginEdit(Kind: TWordEditKind);
begin
  Inc(FEditDepth);
  if FEditDepth > 1 then Exit;
  { Letters that follow each other are one step. }
  if (Kind <> weOther) and (Kind = FLastKind) and (FUndo <> nil) and not HasSelection and
    (ComparePlaces(FCaret, FLastPlace) = 0) then Exit;
  if Length(FUndo) >= UndoSteps then
    Delete(FUndo, 0, 1);
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)] := State;
  FLastKind := Kind;
  Inc(FStep);
end;

procedure TWordDocument.EndEdit;
begin
  Dec(FEditDepth);
  if FEditDepth > 0 then Exit;
  FRedo := nil;
  FAnchor := Place(FAnchor.Para, FAnchor.Offset);
  FCaret := Place(FCaret.Para, FCaret.Offset);
  FLastPlace := FCaret;
  Refresh;
  Announce;
end;

procedure TWordDocument.Undo;
begin
  if not CanUndo then Exit;
  SetLength(FRedo, Length(FRedo) + 1);
  FRedo[High(FRedo)] := State;
  Restore(FUndo[High(FUndo)]);
  SetLength(FUndo, Length(FUndo) - 1);
end;

procedure TWordDocument.Redo;
begin
  if not CanRedo then Exit;
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)] := State;
  Restore(FRedo[High(FRedo)]);
  SetLength(FRedo, Length(FRedo) - 1);
end;

function TWordDocument.CanUndo: Boolean;
begin
  Result := (FEditDepth = 0) and (FUndo <> nil);
end;

function TWordDocument.CanRedo: Boolean;
begin
  Result := (FEditDepth = 0) and (FRedo <> nil);
end;

function TWordDocument.CopyTree(Node: TXmlNode): TXmlNode;
var
  I: Integer;
begin
  Result := FPool.Copy(Node);
  Result.Stamp := FStep;
  for I := 0 to High(Result.Items) do
    if Result.Items[I].Kind = xnElement then
      Result.Items[I] := CopyTree(Result.Items[I]);
end;

function TWordDocument.OwnHost(Host: TWordHost): TXmlNode;
var
  Old, Parent: TXmlNode;
begin
  if Host.Node.Stamp = FStep then
    Exit(Host.Node);
  Old := Host.Node;
  Result := FPool.Copy(Old);
  Result.Stamp := FStep;
  Result.ItemsChanged := True;
  Host.Node := Result;
  if Host.Parent = nil then
  begin
    FPackage.SetRoot(FStory.PartName, Result);
    FStory.FRoot := Result;
    Exit;
  end;
  Parent := OwnHost(Host.Parent);
  Parent.Items[Parent.IndexOf(Old)] := Result;
end;

function TWordDocument.OwnNode(Host: TWordHost): TXmlNode;
begin
  Result := OwnHost(Host);
end;

function TWordDocument.OwnPara(Index: Integer): TXmlNode;
var
  Parent: TXmlNode;
begin
  Result := FStory.Paras[Index].Node;
  if Result.Stamp = FStep then Exit;
  Parent := OwnHost(FStory.Paras[Index].Host);
  Result := CopyTree(Result);
  Result.ItemsChanged := True;
  Parent.Items[Parent.IndexOf(FStory.Paras[Index].Node)] := Result;
  FStory.Paras[Index].Node := Result;
  FStory.FHasMarkers := False;
end;

{ After blocks came or went }
procedure TWordDocument.Rebuild;
begin
  FStory.Build(FPackage.Root(FStory.PartName), FStyles);
end;

procedure TWordDocument.Renew;
begin
  Rebuild;
end;

function TWordDocument.Parse(const Xml: string): TXmlNode;
begin
  Result := FPool.Parse(Xml);
end;

{ Properties }

function OrderOf(const Name: string; const Order: array of string): Integer;
begin
  for Result := 0 to High(Order) do
    if Order[Result] = Name then
      Exit;
  Result := MaxInt;
end;

procedure TWordDocument.PutProp(Props, Node: TXmlNode; const Order: array of string);
var
  I, Rank: Integer;
begin
  Props.ItemsChanged := True;
  for I := 0 to High(Props.Items) do
    if Props.Items[I].Name = Node.Name then
    begin
      Props.Items[I] := Node;
      Exit;
    end;
  Rank := OrderOf(Node.Name, Order);
  for I := 0 to High(Props.Items) do
    if (Props.Items[I].Kind = xnElement) and (OrderOf(Props.Items[I].Name, Order) > Rank) then
    begin
      InsertNode(Props.Items, I, Node);
      Exit;
    end;
  AddNode(Props.Items, Node);
end;

procedure RemoveNamed(Props: TXmlNode; const Name: string);
var
  I: Integer;
begin
  for I := High(Props.Items) downto 0 do
    if Props.Items[I].Name = Name then
    begin
      RemoveNodes(Props.Items, I, 1);
      Props.ItemsChanged := True;
    end;
end;

procedure TWordDocument.ChangeProp(Props: TXmlNode; const Change: TWordPropChange;
  const Order: array of string);
var
  Node: TXmlNode;
  I: Integer;
begin
  Node := Props.Child(Change.Name);
  if Change.Mode = pcRemove then
  begin
    RemoveNamed(Props, Change.Name);
    Exit;
  end;
  if (Node = nil) or (Change.Mode = pcSet) then
    Node := FPool.NewElement(Change.Name, [])
  else
    Node := CopyTree(Node);
  I := 0;
  while I < High(Change.Attributes) do
  begin
    if (Change.Attributes[I + 1] = '') and (Change.Mode = pcMerge) then
      Node.RemoveAttribute(Change.Attributes[I])
    else
      Node.SetAttribute(Change.Attributes[I], Change.Attributes[I + 1]);
    Inc(I, 2);
  end;
  if (Change.Mode = pcMerge) and (Length(Node.Attributes) = 0) and (Length(Node.Items) = 0) then
    RemoveNamed(Props, Change.Name)
  else
    PutProp(Props, Node, Order);
end;

{ The properties of an element that belongs to the change: its first child, made when needed }
function TWordDocument.PropsOf(Node: TXmlNode; const Name: string): TXmlNode;
begin
  Result := Node.Child(Name);
  Node.ItemsChanged := True;
  if Result = nil then
  begin
    Result := FPool.NewElement(Name, []);
    Result.Stamp := FStep;
    InsertNode(Node.Items, 0, Result);
  end
  else if Result.Stamp <> FStep then
  begin
    Node.Items[Node.IndexOf(Result)] := CopyTree(Result);
    Result := Node.Child(Name);
  end;
  Result.ItemsChanged := True;
end;

function TWordDocument.OwnProps(Para: TXmlNode): TXmlNode;
begin
  Result := PropsOf(Para, 'w:pPr');
end;

{ Letters }

procedure TWordDocument.Touch(Para: TXmlNode; const Path: TWordNodePath);
var
  Node: TXmlNode;
begin
  Para.ItemsChanged := True;
  for Node in Path do
    Node.ItemsChanged := True;
end;

{ Writes text into a w:t }
procedure SetItemText(Pool: TXmlPool; Item: TXmlNode; const Text: string);
begin
  Item.Items := nil;
  AddNode(Item.Items, Pool.NewRaw(EscapeXml(Text)));
  Item.ItemsChanged := True;
  if (Text <> '') and ((Text[1] = ' ') or (Text[Length(Text)] = ' ')) and
    (Item.Attribute('xml:space') <> 'preserve') then
    Item.SetAttribute('xml:space', 'preserve');
end;

{ Makes sure that a run ends at this place, when there is one that goes over it }
procedure TWordDocument.SplitRun(Para: TXmlNode; Offset: Integer);
var
  Content: TWordContent;
  Index, At, K: Integer;
  Piece: TWordPiece;
  Atom: TWordAtom;
  Run, Second, Parent, Item: TXmlNode;
  Text: string;
begin
  Content := ContentOf(Para);
  Index := Content.PieceBehind(Offset);
  if Index < 0 then Exit;
  Piece := Content.Pieces[Index];
  if (Piece.Run = nil) or
    (Piece.Start = Offset) and ((Index = 0) or (Content.Pieces[Index - 1].Run <> Piece.Run)) then
    Exit;
  Atom := Content.Atoms[Piece.FirstAtom];
  Run := Atom.Run;
  At := Run.IndexOf(Atom.Item);
  Second := FPool.Copy(Run);
  Second.Stamp := FStep;
  Second.ItemsChanged := True;
  Second.Items := nil;
  if Run.Child('w:rPr') <> nil then
    AddNode(Second.Items, CopyTree(Run.Child('w:rPr')));
  if Offset > Piece.Start then
  begin
    { Only text has more than one place inside. }
    Text := ItemText(Atom.Item);
    Item := CopyTree(Atom.Item);
    SetItemText(FPool, Item, Copy(Text, Offset - Piece.Start + 1, MaxInt));
    AddNode(Second.Items, Item);
    SetItemText(FPool, Atom.Item, Copy(Text, 1, Offset - Piece.Start));
    Inc(At);
  end;
  for K := At to High(Run.Items) do
    AddNode(Second.Items, Run.Items[K]);
  SetLength(Run.Items, At);
  Parent := Para;
  if Length(Atom.Path) > 1 then
    Parent := Atom.Path[High(Atom.Path) - 1];
  InsertNode(Parent.Items, Parent.IndexOf(Run) + 1, Second);
  Touch(Para, Atom.Path);
  ForgetContent(Para);
end;

{ Where new runs go: into which element, and before which of its items }
procedure TWordDocument.PlaceFor(Para: TXmlNode; Offset: Integer; out Parent: TXmlNode;
  out Index: Integer; out Path: TWordNodePath);
var
  Content: TWordContent;
  I, Left, Right, Level, First, Last: Integer;
  Atom: TWordAtom;
  Behind: Boolean;
begin
  Content := ContentOf(Para);
  Left := -1;
  Right := -1;
  for I := 0 to High(Content.Pieces) do
    if Content.Pieces[I].Start + Content.Pieces[I].Count <= Offset then
      Left := I
    else if Right < 0 then
      Right := I;
  Path := nil;
  Parent := Para;
  if (Left < 0) and (Right < 0) then
  begin
    Index := Length(Para.Items);
    Exit;
  end;
  Behind := Left >= 0;
  I := Left;
  if not Behind then
    I := Right;
  { The numbers and texts of a field stay together. }
  First := Content.Pieces[I].FirstAtom;
  Last := Content.Pieces[I].LastAtom;
  if (Content.Pieces[I].Field >= 0) and ((Left < 0) or (Right < 0) or
    (Content.Pieces[Left].Field <> Content.Pieces[Right].Field)) then
  begin
    First := Content.Fields[Content.Pieces[I].Field].FirstAtom;
    if Content.Fields[Content.Pieces[I].Field].Whole then
      Last := Content.Fields[Content.Pieces[I].Field].LastAtom;
  end;
  if Behind then
    Atom := Content.Atoms[Last]
  else
    Atom := Content.Atoms[First];
  { Out of links when the place is at their edge, and out of what was deleted }
  Level := High(Atom.Path);
  if Atom.Run = nil then
    Level := Length(Atom.Path);
  for I := High(Atom.Path) downto 0 do
    if (Atom.Path[I].Name = 'w:del') or (Atom.Path[I].Name = 'w:moveFrom') or
      (Atom.Path[I].Name = 'w:fldSimple') or
      (Atom.Path[I].Name = 'w:hyperlink') and not ((Left >= 0) and (Right >= 0) and
        (Content.Pieces[Left].Link = Atom.Path[I]) and
        (Content.Pieces[Right].Link = Atom.Path[I])) then
      Level := I;
  Path := Copy(Atom.Path, 0, Level);
  if Level > 0 then
    Parent := Atom.Path[Level - 1];
  if Level <= High(Atom.Path) then
    Index := Parent.IndexOf(Atom.Path[Level])
  else
    Index := Parent.IndexOf(Atom.Item);
  if Behind then
    Inc(Index);
end;

function TWordDocument.NewRevisionId: string;
begin
  { They only have to be different from each other. }
  Inc(FVersion);
  Result := IntToStr(900000 + FVersion);
end;

function TWordDocument.ChangeAttributes: TStringArray;
begin
  Result := ['w:id', NewRevisionId, 'w:author', FAuthor, 'w:date',
    FormatDateTime('yyyy"-"mm"-"dd"T"hh":"nn":00Z"', Now)];
end;

procedure TWordDocument.InsertRuns(Para: TXmlNode; Offset: Integer; const Nodes: TXmlNodes);
var
  Parent, Node, Around: TXmlNode;
  Index: Integer;
  Path: TWordNodePath;
  Marked: Boolean;
begin
  if Nodes = nil then Exit;
  SplitRun(Para, Offset);
  PlaceFor(Para, Offset, Parent, Index, Path);
  Marked := not FTrack;
  for Node in Path do
    if Node.Name = 'w:ins' then
      Marked := True;
  if Marked then
    for Node in Nodes do
    begin
      InsertNode(Parent.Items, Index, Node);
      Inc(Index);
    end
  else
  begin
    Around := FPool.NewElement('w:ins', ChangeAttributes);
    Around.Stamp := FStep;
    Around.Items := Copy(Nodes);
    InsertNode(Parent.Items, Index, Around);
  end;
  Touch(Para, Path);
  ForgetContent(Para);
end;

{ Adds text to a run. Tabs and breaks are elements of their own. }
procedure AddLetters(Pool: TXmlPool; Run: TXmlNode; const Text: string);
var
  I, First: Integer;

  procedure AddText(Behind: Integer);
  var
    Item: TXmlNode;
  begin
    if Behind > First then
    begin
      Item := Pool.NewElement('w:t', []);
      SetItemText(Pool, Item, Copy(Text, First, Behind - First));
      AddNode(Run.Items, Item);
    end;
    First := Behind + 1;
  end;

begin
  First := 1;
  for I := 1 to Length(Text) do
    if Text[I] < ' ' then
    begin
      AddText(I);
      if Text[I] = #9 then
        AddNode(Run.Items, Pool.NewElement('w:tab', []))
      else if Text[I] in [#10, #11] then
        AddNode(Run.Items, Pool.NewElement('w:br', []));
    end;
  AddText(Length(Text) + 1);
end;

{ Letters go into the text that is there when they look the same. }
function TWordDocument.TypeInto(Para: TXmlNode; Offset: Integer; const Text: string): Boolean;
var
  Content: TWordContent;
  Index, I, At, Own: Integer;
  Piece: TWordPiece;
  Atom: TWordAtom;
  Parent: TXmlNode;
  Path: TWordNodePath;
  Old: string;
begin
  Result := False;
  if FPending <> nil then Exit;
  for I := 1 to Length(Text) do
    if Text[I] < ' ' then Exit;
  Content := ContentOf(Para);
  Index := -1;
  for I := 0 to High(Content.Pieces) do
    if (Content.Pieces[I].Start < Offset) and
      (Content.Pieces[I].Start + Content.Pieces[I].Count >= Offset) then
      Index := I;
  { At the start, or behind something that is no text, the letters belong to those behind. }
  if (Index < 0) or (Content.Pieces[Index].Kind <> wkText) then
    Index := Content.PieceBehind(Offset);
  if Index < 0 then Exit;
  Piece := Content.Pieces[Index];
  Atom := Content.Atoms[Piece.FirstAtom];
  if (Piece.Kind <> wkText) or (Atom.Item.Name <> 'w:t') or
    FTrack and (Piece.Change <> wcgInserted) then Exit;
  if (Piece.Start = Offset) or (Piece.Start + Piece.Count = Offset) then
  begin
    { At its edge the place can be outside of a link or a field. }
    PlaceFor(Para, Offset, Parent, At, Path);
    if Length(Path) <> High(Atom.Path) then Exit;
    Own := Parent.IndexOf(Atom.Run);
    if (Own < 0) or (Own <> At) and (Own <> At - 1) then Exit;
  end;
  Old := ItemText(Atom.Item);
  Insert(Text, Old, Offset - Piece.Start + 1);
  SetItemText(FPool, Atom.Item, Old);
  Touch(Para, Atom.Path);
  ForgetContent(Para);
  Result := True;
end;

procedure TWordDocument.InsertLetters(Para: TXmlNode; Offset: Integer; const Text: string);
var
  Content: TWordContent;
  Before, Behind: Integer;
  RPr, Run: TXmlNode;
  Change: TWordPropChange;
begin
  if (Text = '') or TypeInto(Para, Offset, Text) then Exit;
  Content := ContentOf(Para);
  RPr := RunLook(Para, Offset);
  if RPr <> nil then
    RPr := CopyTree(RPr)
  else
    RPr := FPool.NewElement('w:rPr', []);
  RemoveNamed(RPr, 'w:ins');
  RemoveNamed(RPr, 'w:del');
  RemoveNamed(RPr, 'w:rPrChange');
  Before := Content.PieceBefore(Offset);
  Behind := Content.PieceBehind(Offset);
  { What is written behind a link does not look like one. }
  if (Before >= 0) and (Content.Pieces[Before].Link <> nil) and
    ((Behind < 0) or (Content.Pieces[Behind].Link <> Content.Pieces[Before].Link)) then
    RemoveNamed(RPr, 'w:rStyle');
  for Change in FPending do
    ChangeProp(RPr, Change, RPrOrder);
  Run := FPool.NewElement('w:r', []);
  if Length(RPr.Items) > 0 then
    AddNode(Run.Items, RPr);
  AddLetters(FPool, Run, Text);
  InsertRuns(Para, Offset, [Run]);
end;

{ Takes an item out, with the elements that are empty then }
procedure TWordDocument.TakeAtom(Para: TXmlNode; const Atom: TWordAtom);
var
  Parent, Node: TXmlNode;
  I, At: Integer;

  function IsEmpty(Node: TXmlNode): Boolean;
  var
    Item: TXmlNode;
  begin
    for Item in Node.Items do
      if (Item.Kind = xnElement) and (Item.Name <> 'w:rPr') then
        Exit(False);
    Result := True;
  end;

begin
  Touch(Para, Atom.Path);
  Node := Atom.Item;
  for I := High(Atom.Path) downto -1 do
  begin
    Parent := Para;
    if I >= 0 then
      Parent := Atom.Path[I];
    At := Parent.IndexOf(Node);
    if At < 0 then Exit;
    RemoveNodes(Parent.Items, At, 1);
    Node := Parent;
    { A control without anything in it would be broken. }
    if (I < 0) or not IsEmpty(Parent) or (Parent.Name = 'w:sdtContent') then Exit;
  end;
end;

{ The atoms of the pieces between two places, and the codes of fields whose result is all there }
procedure FindAtoms(Content: TWordContent; First, Behind: Integer; out Taken: TBits);
var
  I, J: Integer;
  Whole: Boolean;
  Field: TWordField;
begin
  Taken := TBits.Create(Content.AtomCount + 1);
  for I := 0 to High(Content.Pieces) do
    with Content.Pieces[I] do
      if (Start >= First) and (Start + Count <= Behind) then
        for J := FirstAtom to LastAtom do
          Taken[J] := True;
  for J := 0 to High(Content.Fields) do
  begin
    Field := Content.Fields[J];
    if not Field.Whole then Continue;
    Whole := False;
    for I := 0 to High(Content.Pieces) do
      if Content.Pieces[I].Field = J then
      begin
        Whole := (Content.Pieces[I].Start >= First) and
          (Content.Pieces[I].Start + Content.Pieces[I].Count <= Behind);
        if not Whole then Break;
      end;
    if Whole then
      for I := Field.FirstAtom to Field.LastAtom do
        Taken[I] := True;
  end;
end;

procedure TWordDocument.DeleteLetters(Para: TXmlNode; First, Behind: Integer);
var
  Content: TWordContent;
  Taken: TBits;
  I, A, B: Integer;
  Piece: TWordPiece;
  Text: string;
begin
  if First >= Behind then Exit;
  if FTrack then
  begin
    StrikeLetters(Para, First, Behind);
    Exit;
  end;
  Content := ContentOf(Para);
  FindAtoms(Content, First, Behind, Taken);
  try
    for Piece in Content.Pieces do
    begin
      A := Max(First, Piece.Start);
      B := Min(Behind, Piece.Start + Piece.Count);
      if (A >= B) or Taken[Piece.FirstAtom] or (Piece.Kind <> wkText) then Continue;
      Text := ItemText(Content.Atoms[Piece.FirstAtom].Item);
      Delete(Text, A - Piece.Start + 1, B - A);
      SetItemText(FPool, Content.Atoms[Piece.FirstAtom].Item, Text);
      Touch(Para, Content.Atoms[Piece.FirstAtom].Path);
    end;
    for I := Content.AtomCount - 1 downto 0 do
      if Taken[I] then
        TakeAtom(Para, Content.Atoms[I]);
  finally
    Taken.Free;
  end;
  ForgetContent(Para);
end;

{ Marks letters as deleted. Those that are marked as new go away. }
procedure TWordDocument.StrikeLetters(Para: TXmlNode; First, Behind: Integer);
var
  Content: TWordContent;
  Taken: TBits;
  I, J, K: Integer;
  Atom: TWordAtom;
  Runs: TXmlNodes;
  Parents: TXmlNodes;
  Run, Parent, Around, Item, Fresh: TXmlNode;
  IsNew, IsOld: Boolean;
begin
  SplitRun(Para, First);
  SplitRun(Para, Behind);
  Content := ContentOf(Para);
  FindAtoms(Content, First, Behind, Taken);
  Runs := nil;
  Parents := nil;
  try
    for I := Content.AtomCount - 1 downto 0 do
    begin
      if not Taken[I] then Continue;
      Atom := Content.Atoms[I];
      IsNew := False;
      IsOld := False;
      for Item in Atom.Path do
        if Item.Name = 'w:ins' then
          IsNew := True
        else if (Item.Name = 'w:del') or (Item.Name = 'w:moveFrom') then
          IsOld := True;
      if IsOld then Continue;
      if IsNew or (Atom.Run = nil) then
      begin
        TakeAtom(Para, Atom);
        Continue;
      end;
      Touch(Para, Atom.Path);
      if IndexOfNode(Runs, Atom.Run) < 0 then
      begin
        AddNode(Runs, Atom.Run);
        Parent := Para;
        if Length(Atom.Path) > 1 then
          Parent := Atom.Path[High(Atom.Path) - 1];
        AddNode(Parents, Parent);
      end;
    end;
  finally
    Taken.Free;
  end;
  for K := 0 to High(Runs) do
  begin
    Run := Runs[K];
    for J := 0 to High(Run.Items) do
      if (Run.Items[J].Name = 'w:t') or (Run.Items[J].Name = 'w:instrText') then
      begin
        if Run.Items[J].Name = 'w:t' then
          Fresh := FPool.NewElement('w:delText', [])
        else
          Fresh := FPool.NewElement('w:delInstrText', []);
        SetItemText(FPool, Fresh, ItemText(Run.Items[J]));
        Run.Items[J] := Fresh;
        Run.ItemsChanged := True;
      end;
    Around := FPool.NewElement('w:del', ChangeAttributes);
    Around.Stamp := FStep;
    AddNode(Around.Items, Run);
    Parents[K].Items[Parents[K].IndexOf(Run)] := Around;
  end;
  ForgetContent(Para);
end;

procedure TWordDocument.FormatLetters(Para: TXmlNode; First, Behind: Integer;
  const Changes: TWordPropChanges);
var
  Content: TWordContent;
  Piece: TWordPiece;
  Done: TXmlNodes;
  Change: TWordPropChange;
  RPr: TXmlNode;
begin
  if First >= Behind then Exit;
  SplitRun(Para, First);
  SplitRun(Para, Behind);
  Content := ContentOf(Para);
  Done := nil;
  for Piece in Content.Pieces do
    if (Piece.Start < Behind) and (Piece.Start + Piece.Count > First) and (Piece.Run <> nil) and
      (IndexOfNode(Done, Piece.Run) < 0) then
    begin
      AddNode(Done, Piece.Run);
      RPr := PropsOf(Piece.Run, 'w:rPr');
      for Change in Changes do
        ChangeProp(RPr, Change, RPrOrder);
      if Length(RPr.Items) = 0 then
        RemoveNamed(Piece.Run, 'w:rPr');
      Touch(Para, Content.Atoms[Piece.FirstAtom].Path);
    end;
  ForgetContent(Para);
end;

{ Paragraphs }

function TWordDocument.CutTail(Para: TXmlNode; Offset: Integer): TXmlNodes;
var
  Parent, Outer, Node, Around: TXmlNode;
  Index, K: Integer;
  Path: TWordNodePath;

  procedure TakeFrom(From: TXmlNode; Index: Integer);
  var
    I: Integer;
  begin
    for I := Index to High(From.Items) do
      AddNode(Result, From.Items[I]);
    SetLength(From.Items, Index);
  end;

begin
  Result := nil;
  SplitRun(Para, Offset);
  if (Offset > 0) and (Offset >= Length(ContentOf(Para).Text)) then Exit;
  PlaceFor(Para, Offset, Parent, Index, Path);
  TakeFrom(Parent, Index);
  for K := High(Path) downto 0 do
  begin
    Node := Path[K];
    Outer := Para;
    if K > 0 then
      Outer := Path[K - 1];
    { A link goes on in the other paragraph, and a control stays in one. }
    if (Result <> nil) and (Node.Name <> 'w:sdt') and (Node.Name <> 'w:sdtContent') then
    begin
      Around := FPool.Copy(Node);
      Around.Stamp := FStep;
      Around.ItemsChanged := True;
      Around.Items := Result;
      Result := nil;
      AddNode(Result, Around);
    end;
    TakeFrom(Outer, Outer.IndexOf(Node) + 1);
  end;
  Touch(Para, Path);
  ForgetContent(Para);
end;

{ The ends of bookmarks, comments and fields whose other end is not among these elements }
procedure FindLoose(const Nodes: TXmlNodes; var Loose: TXmlNodes);
var
  Marks, Codes: TXmlNodes;
  I, J: Integer;
  Paired: Boolean;

  procedure Walk(Node, Run: TXmlNode);
  var
    Item: TXmlNode;
    Kind: string;
    K: Integer;
  begin
    if Node.Kind <> xnElement then Exit;
    if (Node.Name = 'w:bookmarkStart') or (Node.Name = 'w:bookmarkEnd') or
      (Node.Name = 'w:commentRangeStart') or (Node.Name = 'w:commentRangeEnd') then
      AddNode(Marks, Node)
    else if (Node.Name = 'w:fldChar') and (Run <> nil) then
    begin
      Kind := Node.Attribute('w:fldCharType');
      if Kind = 'end' then
      begin
        { Everything from the last start on belongs together. }
        K := High(Codes);
        while (K >= 0) and (Codes[K].Child('w:fldChar') <> nil) and
          (Codes[K].Child('w:fldChar').Attribute('w:fldCharType') <> 'begin') or
          (K >= 0) and (Codes[K].Child('w:fldChar') = nil) do
          Dec(K);
        if K >= 0 then
          SetLength(Codes, K)
        else
          AddNode(Codes, Run);
      end
      else
        AddNode(Codes, Run);
    end
    else if (Node.Name = 'w:instrText') and (Run <> nil) and (Codes <> nil) then
      AddNode(Codes, Run);
    if Node.Name = 'w:r' then
      Run := Node;
    for Item in Node.Items do
      Walk(Item, Run);
  end;

begin
  Marks := nil;
  Codes := nil;
  for I := 0 to High(Nodes) do
    Walk(Nodes[I], nil);
  for I := 0 to High(Marks) do
  begin
    Paired := False;
    for J := 0 to High(Marks) do
      if (I <> J) and (Marks[I].Attribute('w:id') = Marks[J].Attribute('w:id')) and
        (Copy(Marks[I].Name, 1, 10) = Copy(Marks[J].Name, 1, 10)) then
        Paired := True;
    if not Paired then
      AddNode(Loose, Marks[I]);
  end;
  for I := 0 to High(Codes) do
    if IndexOfNode(Loose, Codes[I]) < 0 then
      AddNode(Loose, Codes[I]);
end;

{ Puts the next paragraph to the end of this one. Both are in the same element. }
procedure TWordDocument.JoinNext(Index: Integer);
var
  Para, Next, PPr, Old, Sect, Item, Host: TXmlNode;
  IsEmpty: Boolean;
begin
  Para := OwnPara(Index);
  Next := OwnPara(Index + 1);
  Host := OwnHost(FStory.Paras[Index].Host);
  IsEmpty := ContentOf(Para).Text = '';
  Old := Para.Child('w:pPr');
  PPr := Next.Child('w:pPr');
  Sect := ChildOf(PPr, 'w:sectPr');
  if IsEmpty then
  begin
    { An empty paragraph takes the look of the other one. }
    RemoveNamed(Para, 'w:pPr');
    if PPr <> nil then
      InsertNode(Para.Items, 0, PPr);
  end
  else
  begin
    if (Old <> nil) and (Old.Child('w:sectPr') <> nil) or (Sect <> nil) then
    begin
      Old := OwnProps(Para);
      RemoveNamed(Old, 'w:sectPr');
      if Sect <> nil then
        PutProp(Old, Sect, PPrOrder);
    end;
  end;
  for Item in Next.Items do
    if Item.Name <> 'w:pPr' then
      AddNode(Para.Items, Item);
  Para.ItemsChanged := True;
  ForgetContent(Para);
  RemoveNodes(Host.Items, Host.IndexOf(Next), 1);
  Rebuild;
end;

{ Marks the end of a paragraph as new or deleted }
procedure MarkEnd(Document: TWordDocument; Para: TXmlNode; const Name: string;
  const Attributes: array of string);
var
  RPr: TXmlNode;
begin
  RPr := Document.PropsOf(Document.PropsOf(Para, 'w:pPr'), 'w:rPr');
  Document.PutProp(RPr, Document.Pool.NewElement(Name, Attributes), RPrOrder);
end;

function EndMark(Para: TXmlNode; const Name: string): Boolean;
begin
  Result := ChildOf(ChildOf(Para.Child('w:pPr'), 'w:rPr'), Name) <> nil;
end;

procedure TWordDocument.DeleteRange(const First, Behind: TWordPlace);
var
  I, A, B: Integer;
  Host, Para, Last: TXmlNode;
  Taken, Loose: TXmlNodes;
begin
  if First.Para = Behind.Para then
  begin
    if First.Offset < Behind.Offset then
      DeleteLetters(OwnPara(First.Para), First.Offset, Behind.Offset);
    Exit;
  end;
  if FTrack or (FStory.Paras[First.Para].Host <> FStory.Paras[Behind.Para].Host) then
  begin
    for I := Behind.Para downto First.Para do
    begin
      A := 0;
      B := Length(FStory.Text(I));
      if I = First.Para then
        A := First.Offset;
      if I = Behind.Para then
        B := Behind.Offset;
      if A < B then
        DeleteLetters(OwnPara(I), A, B);
      if FTrack and (I < Behind.Para) and
        (FStory.Paras[I].Host = FStory.Paras[I + 1].Host) then
        if EndMark(FStory.Paras[I].Node, 'w:ins') then
          JoinNext(I)
        else
          MarkEnd(Self, OwnPara(I), 'w:del', ChangeAttributes);
    end;
    Exit;
  end;
  Para := OwnPara(First.Para);
  Last := OwnPara(Behind.Para);
  Host := OwnHost(FStory.Paras[First.Para].Host);
  DeleteLetters(Para, First.Offset, MaxInt);
  DeleteLetters(Last, 0, Behind.Offset);
  Taken := nil;
  for I := Host.IndexOf(Last) - 1 downto Host.IndexOf(Para) + 1 do
  begin
    if (Host.Items[I].Kind <> xnElement) or (Copy(Host.Items[I].Name, 1, 10) = 'w:bookmark') or
      (Copy(Host.Items[I].Name, 1, 14) = 'w:commentRange') then Continue;
    InsertNode(Taken, 0, Host.Items[I]);
    RemoveNodes(Host.Items, I, 1);
  end;
  Loose := nil;
  FindLoose(Taken, Loose);
  for I := 0 to High(Loose) do
    AddNode(Para.Items, Loose[I]);
  ForgetContent(Para);
  Rebuild;
  JoinNext(First.Para);
end;

procedure TWordDocument.DeleteSelection;
var
  First: TWordPlace;
begin
  if not HasSelection then Exit;
  BeginEdit;
  try
    First := SelectionStart;
    DeleteRange(First, SelectionEnd);
    FCaret := Place(First.Para, First.Offset);
    FAnchor := FCaret;
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.DeleteBack(ByWord: Boolean);
var
  From, Before: TWordPlace;
begin
  if HasSelection then
  begin
    DeleteSelection;
    Exit;
  end;
  From := FCaret;
  if (From.Offset = 0) and (ParaLook(FStory, From.Para).NumId <> '') then
  begin
    { First the sign of the list goes away. }
    SetList(wlNone);
    Exit;
  end;
  if ByWord then
    Before := NextWord(From, False)
  else
    Before := NextPlace(From, False);
  if ComparePlaces(From, Before) = 0 then Exit;
  if (Before.Para <> From.Para) and
    (FStory.Paras[Before.Para].Host <> FStory.Paras[From.Para].Host) then
  begin
    { Nothing is deleted at the edge of a table. An empty paragraph behind one goes away. }
    Select(Before, Before);
    Exit;
  end;
  BeginEdit(weDeleting);
  try
    if (Before.Para <> From.Para) and not FTrack then
      JoinNext(Before.Para)
    else
      DeleteRange(Before, From);
    FCaret := Before;
    FAnchor := Before;
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.DeleteForward(ByWord: Boolean);
var
  From, Behind: TWordPlace;
begin
  if HasSelection then
  begin
    DeleteSelection;
    Exit;
  end;
  From := FCaret;
  if ByWord then
    Behind := NextWord(From, True)
  else
    Behind := NextPlace(From, True);
  if (ComparePlaces(From, Behind) = 0) or (Behind.Para <> From.Para) and
    (FStory.Paras[Behind.Para].Host <> FStory.Paras[From.Para].Host) then Exit;
  BeginEdit(weDeleting);
  try
    if (Behind.Para <> From.Para) and not FTrack then
      JoinNext(From.Para)
    else
      DeleteRange(From, Behind);
    if FTrack then
      FCaret := Behind
    else
      FCaret := From;
    FAnchor := FCaret;
  finally
    EndEdit;
  end;
end;

{ Makes a new paragraph from what is behind a place. Following is its style when that is another
  one. The rest of its look is that of the paragraph. }
procedure TWordDocument.BreakAt(const At: TWordPlace; Following: TWordStyle);
var
  Para, New, PPr, Host, RPr, Sect, Item: TXmlNode;
  Tail: TXmlNodes;
  AtEnd: Boolean;
begin
  Para := OwnPara(At.Para);
  AtEnd := (At.Offset > 0) and (At.Offset = Length(ContentOf(Para).Text));
  RPr := RunLook(Para, At.Offset);
  Tail := CutTail(Para, At.Offset);
  New := FPool.NewElement('w:p', []);
  New.Stamp := FStep;
  PPr := Para.Child('w:pPr');
  Sect := nil;
  if PPr <> nil then
  begin
    PPr := CopyTree(PPr);
    { A section ends with its last paragraph, which is the new one. }
    Sect := PPr.Child('w:sectPr');
    if Sect <> nil then
      RemoveNamed(OwnProps(Para), 'w:sectPr');
  end
  else
    PPr := FPool.NewElement('w:pPr', []);
  if Following <> nil then
  begin
    PPr := FPool.NewElement('w:pPr', []);
    if not Following.IsDefault then
      PutProp(PPr, FPool.NewElement('w:pStyle', ['w:val', Following.Id]), PPrOrder);
    if Sect <> nil then
      PutProp(PPr, Sect, PPrOrder);
  end
  else
  begin
    RemoveNamed(PPr, 'w:pageBreakBefore');
    RemoveNamed(PPr, 'w:pPrChange');
    { What is written next looks like what is before. }
    if AtEnd and (RPr <> nil) and (RPr.Child('w:rStyle') = nil) then
      PutProp(PPr, CopyTree(RPr), PPrOrder);
    RPr := PPr.Child('w:rPr');
    if RPr <> nil then
    begin
      RemoveNamed(RPr, 'w:ins');
      RemoveNamed(RPr, 'w:del');
      RemoveNamed(RPr, 'w:rPrChange');
      PPr.ItemsChanged := True;
    end;
  end;
  if Length(PPr.Items) > 0 then
    AddNode(New.Items, PPr);
  for Item in Tail do
    AddNode(New.Items, Item);
  Host := OwnHost(FStory.Paras[At.Para].Host);
  InsertNode(Host.Items, Host.IndexOf(Para) + 1, New);
  if FTrack then
    MarkEnd(Self, Para, 'w:ins', ChangeAttributes);
  Rebuild;
end;

procedure TWordDocument.SplitParagraph;
var
  Style, Following: TWordStyle;
  Look: TWordParaResult;
  Pending: TWordPropChanges;
begin
  Pending := FPending;
  BeginEdit;
  try
    DeleteSelection;
    Look := ParaLook(FStory, FCaret.Para);
    if (Look.NumId <> '') and (FStory.Text(FCaret.Para) = '') then
    begin
      { An empty item ends the list. }
      if Look.NumLevel > 0 then
        ChangeLevel(-1)
      else
        SetList(wlNone);
      Exit;
    end;
    Style := Look.Style;
    Following := nil;
    if (Style <> nil) and (Style.Next <> '') and not SameText(Style.Next, Style.Id) and
      (FCaret.Offset > 0) and (FCaret.Offset = Length(FStory.Text(FCaret.Para))) then
      Following := FStyles.Find(Style.Next);
    BreakAt(FCaret, Following);
    FCaret := WordPlace(FCaret.Para + 1, 0);
    FAnchor := FCaret;
    if Following <> nil then
      Pending := nil;
  finally
    EndEdit;
  end;
  FPending := Pending;
end;

function SplitLines(const Text: string): TStringArray;
var
  At, Next: Integer;
begin
  Result := nil;
  At := 1;
  repeat
    Next := PosEx(#10, Text, At);
    if Next = 0 then
      Next := Length(Text) + 1;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := Copy(Text, At, Next - At);
    At := Next + 1;
  until At > Length(Text) + 1;
end;

procedure TWordDocument.InsertText(const Text: string);
var
  Lines: TStringArray;
  Kind: TWordEditKind;
  Clean: string;
  I, First: Integer;
  Para, New, Host, PPr, RPr, Run: TXmlNode;
  Pending: TWordPropChanges;
begin
  Clean := StringReplace(StringReplace(Text, #13#10, #10, [rfReplaceAll]), #13, #10,
    [rfReplaceAll]);
  if Clean = '' then Exit;
  Kind := weTyping;
  if HasSelection or (Pos(#10, Clean) > 0) then
    Kind := weOther;
  Pending := FPending;
  BeginEdit(Kind);
  try
    if HasSelection then
    begin
      DeleteSelection;
      FPending := Pending;
    end;
    Lines := SplitLines(Clean);
    InsertLetters(OwnPara(FCaret.Para), FCaret.Offset, Lines[0]);
    Inc(FCaret.Offset, Length(Lines[0]));
    FAnchor := FCaret;
    if Length(Lines) > 1 then
    begin
      First := FCaret.Para;
      RPr := RunLook(FStory.Paras[First].Node, FCaret.Offset);
      BreakAt(FCaret, nil);
      { The lines between the first and the last one are paragraphs of their own. }
      Para := FStory.Paras[First].Node;
      PPr := Para.Child('w:pPr');
      Host := OwnHost(FStory.Paras[First].Host);
      for I := 1 to High(Lines) - 1 do
      begin
        New := FPool.NewElement('w:p', []);
        if PPr <> nil then
          AddNode(New.Items, CopyTree(PPr));
        if Lines[I] <> '' then
        begin
          Run := FPool.NewElement('w:r', []);
          if RPr <> nil then
            AddNode(Run.Items, CopyTree(RPr));
          AddLetters(FPool, Run, Lines[I]);
          AddNode(New.Items, Run);
        end;
        InsertNode(Host.Items, Host.IndexOf(Para) + I, New);
      end;
      Rebuild;
      FCaret := WordPlace(First + High(Lines), 0);
      FPending := Pending;
      InsertLetters(OwnPara(FCaret.Para), 0, Lines[High(Lines)]);
      FCaret.Offset := Length(Lines[High(Lines)]);
      FAnchor := FCaret;
    end;
    FPending := nil;
  finally
    EndEdit;
  end;
end;

{ Looks }

procedure TWordDocument.FormatText(const Changes: array of TWordPropChange);
var
  List: TWordPropChanges;
  First, Behind: TWordPlace;
  I, J, A, B: Integer;
  Para, RPr: TXmlNode;
  Known: Boolean;
begin
  List := ListOfChanges(Changes);
  if not HasSelection then
  begin
    { They are for what is typed next. }
    for I := 0 to High(List) do
    begin
      Known := False;
      for J := 0 to High(FPending) do
        if FPending[J].Name = List[I].Name then
        begin
          FPending[J] := List[I];
          Known := True;
        end;
      if not Known then
      begin
        SetLength(FPending, Length(FPending) + 1);
        FPending[High(FPending)] := List[I];
      end;
    end;
    Announce;
    Exit;
  end;
  BeginEdit;
  try
    First := SelectionStart;
    Behind := SelectionEnd;
    for I := First.Para to Behind.Para do
    begin
      A := 0;
      B := Length(FStory.Text(I));
      if I = First.Para then
        A := First.Offset;
      if I = Behind.Para then
        B := Behind.Offset;
      Para := OwnPara(I);
      FormatLetters(Para, A, B, List);
      if (I < Behind.Para) or (A = 0) and (B = Length(FStory.Text(I))) then
      begin
        { The end of the paragraph is selected too. }
        RPr := PropsOf(OwnProps(Para), 'w:rPr');
        RemoveNamed(OwnProps(Para), 'w:rPr');
        for J := 0 to High(List) do
          ChangeProp(RPr, List[J], RPrOrder);
        if Length(RPr.Items) > 0 then
          PutProp(OwnProps(Para), RPr, PPrOrder)
        else if Length(OwnProps(Para).Items) = 0 then
          RemoveNamed(Para, 'w:pPr');
        ForgetContent(Para);
      end;
    end;
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.ToggleText(Prop: TWordRunProp);
var
  TurnsOn: Boolean;
begin
  TurnsOn := not (Prop in CaretLook.Look.IsOn);
  case Prop of
    wrBold: FormatText([SwitchProp('w:b', TurnsOn), SwitchProp('w:bCs', TurnsOn)]);
    wrItalic: FormatText([SwitchProp('w:i', TurnsOn), SwitchProp('w:iCs', TurnsOn)]);
    wrStrike: FormatText([SwitchProp('w:strike', TurnsOn)]);
    wrDoubleStrike: FormatText([SwitchProp('w:dstrike', TurnsOn)]);
  end;
end;

procedure TWordDocument.ClearFormat;
var
  Changes: TWordPropChanges;
  I: Integer;
begin
  Changes := nil;
  { Not the marks of changes, which come first, and not the language }
  for I := 2 to High(RPrOrder) do
    if (RPrOrder[I] <> 'w:lang') and (RPrOrder[I] <> 'w:rtl') then
    begin
      SetLength(Changes, Length(Changes) + 1);
      Changes[High(Changes)] := DropProp(RPrOrder[I]);
    end;
  FormatText(Changes);
end;

procedure TWordDocument.FormatParas(const Changes: array of TWordPropChange);
var
  I, J: Integer;
  Para, PPr: TXmlNode;
begin
  BeginEdit;
  try
    for I := SelectionStart.Para to SelectionEnd.Para do
    begin
      Para := OwnPara(I);
      PPr := OwnProps(Para);
      for J := 0 to High(Changes) do
        ChangeProp(PPr, Changes[J], PPrOrder);
      if Length(PPr.Items) = 0 then
        RemoveNamed(Para, 'w:pPr');
      ForgetContent(Para);
    end;
    FStory.FHasMarkers := False;
  finally
    EndEdit;
  end;
end;

{ A style that is not in the document comes from a new one. }
function TWordDocument.EnsureStyle(const Id: string): string;
var
  Blank, Root, Node, Copied: TXmlNode;
  Name: string;
  Style: TWordStyle;
begin
  Style := FStyles.Find(Id);
  if Style <> nil then
    Exit(Style.Id);
  Result := '';
  Blank := FPool.Parse(BlankPart('word/styles.xml'));
  Node := nil;
  for Root in Blank.Items do
    if (Root.Name = 'w:style') and SameText(Root.Attribute('w:styleId'), Id) then
      Node := Root;
  if Node = nil then Exit;
  { Documents of other languages have other ids for the same style. }
  Style := FStyles.FindByName(ValOf(Node, 'w:name'), wsParagraph);
  if Style <> nil then
    Exit(Style.Id);
  Name := FPackage.RelatedPart(FPackage.MainName, 'styles');
  Root := FPackage.Root(Name);
  if Root = nil then Exit;
  BeginEdit;
  try
    Copied := FPool.Copy(Root);
    Copied.ItemsChanged := True;
    AddNode(Copied.Items, CopyTree(Node));
    FPackage.SetRoot(Name, Copied);
    Reread;
  finally
    EndEdit;
  end;
  Result := Node.Attribute('w:styleId');
end;

{ After a part with looks was changed. The story in front stays. }
procedure TWordDocument.Reread;
var
  Part, NoteId: string;
  Kind: TWordStoryKind;
begin
  Part := FStory.PartName;
  NoteId := FStory.NoteId;
  Kind := FStory.Kind;
  ReadSettings;
  if NoteId <> '' then
    FStory := NoteStory(Kind, NoteId)
  else
    FStory := PartStory(Kind, Part);
  FStory.FHasMarkers := False;
end;

procedure TWordDocument.SetStyle(const Id: string);
var
  Style: TWordStyle;
begin
  BeginEdit;
  try
    Style := FStyles.Find(EnsureStyle(Id));
    if Style = nil then Exit;
    if Style.Kind = wsCharacter then
      FormatText([SetProp('w:rStyle', ['w:val', Style.Id])])
    else if Style.IsDefault then
      FormatParas([DropProp('w:pStyle')])
    else
      FormatParas([SetProp('w:pStyle', ['w:val', Style.Id])]);
  finally
    EndEdit;
  end;
end;

{ Lists }

{ The part with the lists, made when there is none }
function TWordDocument.EnsureNumbering: string;
begin
  Result := FPackage.RelatedPart(FPackage.MainName, 'numbering');
  if (Result <> '') and FPackage.Has(Result) then Exit;
  Result := FPackage.AddXmlPart(FolderOf(FPackage.MainName) + 'numbering.xml',
    ContentBase + 'numbering+xml',
    FPool.NewElement('w:numbering', [WordNamespaces[0], WordNamespaces[1]]));
  FPackage.AddRelation(FPackage.MainName, 'numbering', Result);
end;

{ The id of a new list. Its numbers begin with the first one. }
function TWordDocument.NewList(Kind: TWordListKind): string;
var
  Name, AbstractId: string;
  Root, Blank, Node, Item, Num: TXmlNode;
  Index, Next, NextAbstract, Value: Integer;
begin
  Name := EnsureNumbering;
  Root := FPool.Copy(FPackage.Root(Name));
  Root.ItemsChanged := True;
  Next := 1;
  NextAbstract := 0;
  Index := 0;
  AbstractId := '';
  for Item in Root.Items do
    if (Item.Name = 'w:num') and ReadWhole(Item.Attribute('w:numId'), Value) then
      Next := Max(Next, Value + 1)
    else if Item.Name = 'w:abstractNum' then
    begin
      if ReadWhole(Item.Attribute('w:abstractNumId'), Value) then
        NextAbstract := Max(NextAbstract, Value + 1);
      Index := Root.IndexOf(Item) + 1;
    end
    else if Item.Name = 'w:numPicBullet' then
      Index := Root.IndexOf(Item) + 1;
  { The signs of a new document }
  Blank := FPool.Parse(BlankPart('word/numbering.xml'));
  Node := nil;
  for Item in Blank.Items do
    if (Item.Name = 'w:abstractNum') and (Node = nil) and
      ((ValOf(Item.Child('w:lvl'), 'w:numFmt') = 'bullet') = (Kind = wlBullet)) then
      Node := CopyTree(Item);
  AbstractId := IntToStr(NextAbstract);
  Node.SetAttribute('w:abstractNumId', AbstractId);
  { All of these come before the lists that use them. }
  InsertNode(Root.Items, Index, Node);
  Result := IntToStr(Next);
  Num := FPool.NewElement('w:num', ['w:numId', Result]);
  AddNode(Num.Items, FPool.NewElement('w:abstractNumId', ['w:val', AbstractId]));
  Index := High(Root.Items);
  while (Index >= 0) and (Root.Items[Index].Name <> 'w:num') and
    (Root.Items[Index].Name <> 'w:abstractNum') do
    Dec(Index);
  InsertNode(Root.Items, Index + 1, Num);
  FPackage.SetRoot(Name, Root);
  Reread;
end;

function TWordDocument.ListKind: TWordListKind;
var
  Look: TWordParaResult;
  Level: TWordLevel;
begin
  Look := ParaLook(FStory, SelectionStart.Para);
  Level := FNumbering.LevelOf(Look.NumId, Look.NumLevel);
  if Level = nil then
    Result := wlNone
  else if Level.IsBullet then
    Result := wlBullet
  else
    Result := wlNumber;
end;

procedure TWordDocument.SetList(Kind: TWordListKind);
var
  I: Integer;
  NumId: string;
  Para, PPr, NumPr: TXmlNode;
  Style: TWordStyle;

  { The list above goes on when it is of the same kind. }
  function ListAbove: string;
  var
    Look: TWordParaResult;
    Level: TWordLevel;
  begin
    Result := '';
    if SelectionStart.Para = 0 then Exit;
    Look := ParaLook(FStory, SelectionStart.Para - 1);
    Level := FNumbering.LevelOf(Look.NumId, 0);
    if (Level <> nil) and (Level.IsBullet = (Kind = wlBullet)) then
      Result := Look.NumId;
  end;

begin
  BeginEdit;
  try
    NumId := '';
    if Kind <> wlNone then
    begin
      NumId := ListAbove;
      if NumId = '' then
        NumId := NewList(Kind);
    end;
    for I := SelectionStart.Para to SelectionEnd.Para do
    begin
      Para := OwnPara(I);
      PPr := OwnProps(Para);
      Style := FStyles.ParaStyle(PPr);
      RemoveNamed(PPr, 'w:numPr');
      RemoveNamed(PPr, 'w:ind');
      if Kind <> wlNone then
      begin
        NumPr := FPool.NewElement('w:numPr', []);
        AddNode(NumPr.Items, FPool.NewElement('w:ilvl', ['w:val', '0']));
        AddNode(NumPr.Items, FPool.NewElement('w:numId', ['w:val', NumId]));
        PutProp(PPr, NumPr, PPrOrder);
      end
      else if (Style <> nil) and (Style.NumId <> '') then
      begin
        { The style has a list, which is taken back here. }
        NumPr := FPool.NewElement('w:numPr', []);
        AddNode(NumPr.Items, FPool.NewElement('w:numId', ['w:val', '0']));
        PutProp(PPr, NumPr, PPrOrder);
      end;
      if Length(PPr.Items) = 0 then
        RemoveNamed(Para, 'w:pPr');
      ForgetContent(Para);
    end;
    FStory.FHasMarkers := False;
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.ChangeLevel(By: Integer);
var
  I: Integer;
  Para, PPr, NumPr: TXmlNode;
  Look: TWordParaResult;
begin
  BeginEdit;
  try
    for I := SelectionStart.Para to SelectionEnd.Para do
    begin
      Look := ParaLook(FStory, I);
      Para := OwnPara(I);
      PPr := OwnProps(Para);
      if Look.NumId <> '' then
      begin
        NumPr := FPool.NewElement('w:numPr', []);
        AddNode(NumPr.Items, FPool.NewElement('w:ilvl', ['w:val',
          IntToStr(EnsureRange(Look.NumLevel + By, 0, 8))]));
        AddNode(NumPr.Items, FPool.NewElement('w:numId', ['w:val', Look.NumId]));
        PutProp(PPr, NumPr, PPrOrder);
        RemoveNamed(PPr, 'w:ind');
      end
      else
        ChangeProp(PPr, MergeProp('w:ind', ['w:left', IntToStr(Max(0,
          (Look.Look.Left div FDefaultTab + By) * FDefaultTab)), 'w:start', '',
          'w:leftChars', '', 'w:startChars', '']), PPrOrder);
      ForgetContent(Para);
    end;
    FStory.FHasMarkers := False;
  finally
    EndEdit;
  end;
end;

{ Things in the text }

procedure TWordDocument.InsertBreak(const Kind: string);
var
  Run: TXmlNode;
begin
  BeginEdit;
  try
    DeleteSelection;
    Run := FPool.NewElement('w:r', []);
    if Kind = 'line' then
      AddNode(Run.Items, FPool.NewElement('w:br', []))
    else
      AddNode(Run.Items, FPool.NewElement('w:br', ['w:type', Kind]));
    InsertRuns(OwnPara(FCaret.Para), FCaret.Offset, [Run]);
    Inc(FCaret.Offset);
    FAnchor := FCaret;
    if Kind <> 'line' then
    begin
      BreakAt(FCaret, nil);
      FCaret := WordPlace(FCaret.Para + 1, 0);
      FAnchor := FCaret;
    end;
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.InsertLink(const Address, Text: string);
var
  Link, Run, RPr: TXmlNode;
  Shown, Style: string;
begin
  if Trim(Address) = '' then Exit;
  Shown := Text;
  if Shown = '' then
    Shown := SelectedText;
  if (Shown = '') or (Pos(#10, Shown) > 0) then
    Shown := Address;
  BeginEdit;
  try
    Style := EnsureStyle('Hyperlink');
    RPr := RunLook(FStory.Paras[SelectionStart.Para].Node, SelectionStart.Offset + 1);
    DeleteSelection;
    if Address[1] = '#' then
      Link := FPool.NewElement('w:hyperlink', ['w:anchor', Copy(Address, 2, MaxInt)])
    else
      Link := FPool.NewElement('w:hyperlink', [WordNamespaces[2], WordNamespaces[3], 'r:id',
        FPackage.AddRelation(FStory.PartName, 'hyperlink', Address, True)]);
    Run := FPool.NewElement('w:r', []);
    if RPr <> nil then
      RPr := CopyTree(RPr)
    else
      RPr := FPool.NewElement('w:rPr', []);
    if Style <> '' then
      PutProp(RPr, FPool.NewElement('w:rStyle', ['w:val', Style]), RPrOrder);
    if Length(RPr.Items) > 0 then
      AddNode(Run.Items, RPr);
    AddLetters(FPool, Run, Shown);
    AddNode(Link.Items, Run);
    InsertRuns(OwnPara(FCaret.Para), FCaret.Offset, [Link]);
    Inc(FCaret.Offset, Length(Shown));
    FAnchor := FCaret;
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.RemoveLink;
var
  Para, Link, Parent, Item: TXmlNode;
  Content: TWordContent;
  Index, At, I: Integer;
  Path: TWordNodePath;
begin
  Content := FStory.Content(FCaret.Para);
  Index := Content.PieceBefore(FCaret.Offset);
  if (Index < 0) or (Content.Pieces[Index].Link = nil) then
    Index := Content.PieceBehind(FCaret.Offset);
  if (Index < 0) or (Content.Pieces[Index].Link = nil) then Exit;
  BeginEdit;
  try
    Para := OwnPara(FCaret.Para);
    Content := ContentOf(Para);
    Link := Content.Pieces[Index].Link;
    Path := Content.Atoms[Content.Pieces[Index].FirstAtom].Path;
    Parent := Para;
    for I := 1 to High(Path) do
      if Path[I] = Link then
        Parent := Path[I - 1];
    At := Parent.IndexOf(Link);
    RemoveNodes(Parent.Items, At, 1);
    for I := 0 to High(Link.Items) do
    begin
      Item := Link.Items[I];
      if (Item.Name = 'w:r') and (Item.Child('w:rPr') <> nil) then
        RemoveNamed(PropsOf(Item, 'w:rPr'), 'w:rStyle');
      InsertNode(Parent.Items, At + I, Item);
    end;
    Touch(Para, Path);
    ForgetContent(Para);
  finally
    EndEdit;
  end;
end;

function TWordDocument.LinkAt(const At: TWordPlace): string;
var
  Content: TWordContent;
  Index: Integer;
  Found: TWordRelation;
  Link: TXmlNode;
  PlaceName: string;
begin
  Result := '';
  Content := FStory.Content(At.Para);
  Index := Content.PieceBehind(At.Offset);
  if (Index < 0) or (Content.Pieces[Index].Link = nil) and (Content.Pieces[Index].Field < 0) then
    Index := Content.PieceBefore(At.Offset);
  if Index < 0 then Exit;
  Link := Content.Pieces[Index].Link;
  if Link <> nil then
  begin
    if FPackage.Relation(FStory.PartName, Link.Attribute('r:id'), Found) then
      Result := Found.Target;
    if Link.Attribute('w:anchor') <> '' then
      Result := Result + '#' + Link.Attribute('w:anchor');
    Exit;
  end;
  Index := Content.Pieces[Index].Field;
  if (Index >= 0) and (FieldName(Content.Fields[Index].Code) = 'HYPERLINK') then
  begin
    ReadLinkField(Content.Fields[Index].Code, Result, PlaceName);
    if PlaceName <> '' then
      Result := Result + '#' + PlaceName;
  end;
end;

procedure TWordDocument.InsertField(const Name: string);
const
  Steps: array[0..4] of string = ('begin', '', 'separate', '1', 'end');
var
  Nodes: TXmlNodes;
  RPr, Run, Item: TXmlNode;
  I: Integer;
begin
  BeginEdit;
  try
    DeleteSelection;
    RPr := RunLook(FStory.Paras[FCaret.Para].Node, FCaret.Offset);
    Nodes := nil;
    for I := 0 to High(Steps) do
    begin
      Run := FPool.NewElement('w:r', []);
      if RPr <> nil then
        AddNode(Run.Items, CopyTree(RPr));
      if I = 1 then
      begin
        Item := FPool.NewElement('w:instrText', []);
        SetItemText(FPool, Item, ' ' + Name + ' ');
      end
      else if I = 3 then
      begin
        Item := FPool.NewElement('w:t', []);
        SetItemText(FPool, Item, '1');
      end
      else
        Item := FPool.NewElement('w:fldChar', ['w:fldCharType', Steps[I]]);
      AddNode(Run.Items, Item);
      AddNode(Nodes, Run);
    end;
    InsertRuns(OwnPara(FCaret.Para), FCaret.Offset, Nodes);
    Inc(FCaret.Offset, Length(ObjectSign));
    FAnchor := FCaret;
  finally
    EndEdit;
  end;
end;

function EmuText(Points: Double): string;
begin
  Result := IntToStr(Round(Points * 12700));
end;

procedure TWordDocument.InsertPicture(const Data: TBytes; const Extension: string;
  Width, Height: Double);
const
  Main = 'http://schemas.openxmlformats.org/drawingml/2006/';
var
  Run: TXmlNode;
  Id, Number, Size: string;
begin
  BeginEdit;
  try
    DeleteSelection;
    Id := FPackage.AddRelation(FStory.PartName, 'image', FPackage.AddMedia(Extension, Data));
    Number := NewRevisionId;
    Size := 'cx="' + EmuText(Width) + '" cy="' + EmuText(Height) + '"';
    Run := FPool.Parse('<w:r><w:drawing><wp:inline xmlns:wp="' + Main +
      'wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent ' + Size +
      '/><wp:docPr id="' + Number + '" name="Picture ' + Number + '"/>' +
      '<a:graphic xmlns:a="' + Main + 'main"><a:graphicData uri="' + Main + 'picture">' +
      '<pic:pic xmlns:pic="' + Main + 'picture"><pic:nvPicPr><pic:cNvPr id="' + Number +
      '" name="Picture ' + Number + '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>' +
      '<a:blip xmlns:r="' + WordNamespaces[3] + '" r:embed="' + Id + '"/>' +
      '<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/>' +
      '<a:ext ' + Size + '/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>');
    InsertRuns(OwnPara(FCaret.Para), FCaret.Offset, [Run]);
    Inc(FCaret.Offset, Length(ObjectSign));
    FAnchor := FCaret;
  finally
    EndEdit;
  end;
end;

function TWordDocument.DrawingAt(const At: TWordPlace): TXmlNode;
var
  Content: TWordContent;
  Index: Integer;
begin
  Content := FStory.Content(At.Para);
  Index := Content.PieceBehind(At.Offset);
  if (Index >= 0) and (Content.Pieces[Index].Kind = wkDrawing) and
    (Content.Pieces[Index].Start = At.Offset) then
    Result := Content.Atoms[Content.Pieces[Index].FirstAtom].Item
  else
    Result := nil;
end;

procedure TWordDocument.ResizeDrawing(const At: TWordPlace; Width, Height: Double);
var
  Para, Item: TXmlNode;
  Content: TWordContent;
  Index: Integer;

  { The size of the frame, and that of the picture inside when there is only one }
  function Change(Node: TXmlNode; const InGroup: Boolean): Boolean;
  var
    Child: TXmlNode;
  begin
    Result := False;
    for Child in Node.Items do
    begin
      if Child.Kind <> xnElement then Continue;
      if (Child.Name = 'wp:extent') or (Child.Name = 'a:ext') and (Node.Name = 'a:xfrm') and
        not InGroup then
      begin
        Child.SetAttribute('cx', EmuText(Width));
        Child.SetAttribute('cy', EmuText(Height));
        Result := True;
      end
      else if (Child.Name <> 'w:txbxContent') and
        Change(Child, InGroup or (Child.Name = 'wpg:wgp') or (Child.Name = 'wpc:wpc')) then
        Result := True;
    end;
    if Result then
      Node.ItemsChanged := True;
  end;

begin
  if (DrawingAt(At) = nil) or (Width < 1) or (Height < 1) then Exit;
  BeginEdit;
  try
    Para := OwnPara(At.Para);
    Content := ContentOf(Para);
    Index := Content.PieceBehind(At.Offset);
    Item := Content.Atoms[Content.Pieces[Index].FirstAtom].Item;
    if Change(Item, False) then
      Touch(Para, Content.Atoms[Content.Pieces[Index].FirstAtom].Path);
    ForgetContent(Para);
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.InsertBlock(const Xml: string);
var
  Host, Para, Node, Item: TXmlNode;
  At: Integer;
begin
  BeginEdit;
  try
    DeleteSelection;
    if FStory.Text(FCaret.Para) <> '' then
    begin
      if FCaret.Offset > 0 then
      begin
        BreakAt(FCaret, nil);
        FCaret := WordPlace(FCaret.Para + 1, 0);
      end;
    end;
    Para := OwnPara(FCaret.Para);
    Host := OwnHost(FStory.Paras[FCaret.Para].Host);
    At := Host.IndexOf(Para);
    Node := FPool.Parse('<x>' + Xml + '</x>');
    for Item in Node.Items do
    begin
      InsertNode(Host.Items, At, Item);
      Inc(At);
    end;
    Rebuild;
    FAnchor := FCaret;
  finally
    EndEdit;
  end;
end;

function TWordDocument.BookmarkPlace(const Name: string; out At: TWordPlace): Boolean;
var
  I: Integer;

  function Has(Node: TXmlNode): Boolean;
  var
    Item: TXmlNode;
  begin
    Result := (Node.Name = 'w:bookmarkStart') and SameText(Node.Attribute('w:name'), Name);
    for Item in Node.Items do
      if not Result and (Item.Kind = xnElement) then
        Result := Has(Item);
  end;

begin
  Result := False;
  for I := 0 to FStory.Count - 1 do
    if Has(FStory.Paras[I].Node) then
    begin
      At := WordPlace(I, 0);
      Exit(True);
    end;
end;

{ Sections }

function TWordDocument.ReadSection(Node: TXmlNode; const Before: TWordSection): TWordSection;
const
  Kinds: array[TWordHeaderKind] of string = ('default', 'first', 'even');
var
  Item, Child: TXmlNode;
  Kind: TWordHeaderKind;
  Text, Target: string;
  Gutter, Room, I, Count, Space: Integer;
  Value: Boolean;

  function Whole(Node: TXmlNode; const Name: string; Default: Integer): Integer;
  begin
    Result := Default;
    if Node <> nil then
      Result := WholeOf(Node.Attribute(Name), Default);
  end;

begin
  Result := Default(TWordSection);
  Result.Node := Node;
  { A section without its own headers has those of the one before. }
  Result.Headers := Before.Headers;
  Result.Footers := Before.Footers;
  Item := ChildOf(Node, 'w:pgSz');
  { Pages that are far too large are a mistake in the file. }
  Result.Width := EnsureRange(Whole(Item, 'w:w', 12240), 1440, 31680);
  Result.Height := EnsureRange(Whole(Item, 'w:h', 15840), 1440, 31680);
  Result.Landscape := (Item <> nil) and (Item.Attribute('w:orient') = 'landscape');
  Item := ChildOf(Node, 'w:pgMar');
  Gutter := Max(0, Whole(Item, 'w:gutter', 0));
  Result.Top := Whole(Item, 'w:top', 1440);
  Result.Bottom := Whole(Item, 'w:bottom', 1440);
  Result.FixedTop := Result.Top < 0;
  Result.FixedBottom := Result.Bottom < 0;
  Result.Top := Abs(Result.Top);
  Result.Bottom := Abs(Result.Bottom);
  Result.Left := Max(0, Whole(Item, 'w:left', 1440)) + Gutter;
  Result.Right := Max(0, Whole(Item, 'w:right', 1440));
  Result.Header := Max(0, Whole(Item, 'w:header', 720));
  Result.Footer := Max(0, Whole(Item, 'w:footer', 720));
  { There is always some room for text. }
  if Result.Left + Result.Right > Result.Width - 360 then
  begin
    Result.Left := Min(Result.Left, Result.Width div 3);
    Result.Right := Min(Result.Right, Result.Width div 3);
  end;
  if Result.Top + Result.Bottom > Result.Height - 720 then
  begin
    Result.Top := Min(Result.Top, Result.Height div 3);
    Result.Bottom := Min(Result.Bottom, Result.Height div 3);
  end;
  Result.TitlePage := SwitchOf(Node, 'w:titlePg', Value) and Value;
  Result.Start := ValOf(Node, 'w:type');
  if Result.Start = '' then
    Result.Start := 'nextPage';
  Result.VAlign := ValOf(Node, 'w:vAlign');
  Room := Result.Width - Result.Left - Result.Right;
  Item := ChildOf(Node, 'w:cols');
  Space := Max(0, Whole(Item, 'w:space', 720));
  Count := EnsureRange(Whole(Item, 'w:num', 1), 1, 45);
  if (Item <> nil) and (Item.Child('w:col') <> nil) and
    not IsOnText(Item.Attribute('w:equalWidth', '0')) then
  begin
    for Child in Item.Items do
      if (Child.Name = 'w:col') and (Whole(Child, 'w:w', 0) > 0) then
      begin
        SetLength(Result.Columns, Length(Result.Columns) + 1);
        SetLength(Result.Spaces, Length(Result.Columns));
        Result.Columns[High(Result.Columns)] := Whole(Child, 'w:w', 0);
        Result.Spaces[High(Result.Spaces)] := Max(0, Whole(Child, 'w:space', 0));
      end;
    if Length(Result.Columns) < 2 then
      Result.Columns := nil;
  end;
  if Result.Columns = nil then
  begin
    if (Room - Space * (Count - 1)) div Count < 360 then
      Count := 1;
    SetLength(Result.Columns, Count);
    SetLength(Result.Spaces, Count);
    for I := 0 to Count - 1 do
    begin
      Result.Columns[I] := (Room - Space * (Count - 1)) div Count;
      Result.Spaces[I] := Space;
    end;
  end;
  Result.ColumnLine := (Item <> nil) and Item.Has('w:sep') and IsOnText(Item.Attribute('w:sep'));
  Item := ChildOf(Node, 'w:docGrid');
  if (Item <> nil) and (Item.Attribute('w:type') <> '') and
    (Item.Attribute('w:type') <> 'default') then
  begin
    Result.Grid := Max(0, Whole(Item, 'w:linePitch', 0));
    if Item.Attribute('w:type') <> 'lines' then
      { It is written in parts of a point, 4096 to one. }
      Result.GridLetter := Round(Whole(Item, 'w:charSpace', 0) * 20 / 4096);
  end;
  Item := ChildOf(Node, 'w:pgNumType');
  Result.PageStart := Whole(Item, 'w:start', -1);
  if Item <> nil then
    Result.PageFormat := Item.Attribute('w:fmt');
  Item := ChildOf(Node, 'w:pgBorders');
  FStyles.Theme.ReadBorders(Item, Result.Borders);
  Result.BordersFromText := (Item <> nil) and (Item.Attribute('w:offsetFrom') <> 'page');
  if Node = nil then Exit;
  for Item in Node.Items do
    if (Item.Name = 'w:headerReference') or (Item.Name = 'w:footerReference') then
    begin
      Text := Item.Attribute('w:type', 'default');
      Target := FPackage.Target(FPackage.MainName, Item.Attribute('r:id'));
      if not FPackage.Has(Target) then Continue;
      for Kind := Low(Kind) to High(Kind) do
        if Kinds[Kind] = Text then
          if Item.Name = 'w:headerReference' then
            Result.Headers[Kind] := Target
          else
            Result.Footers[Kind] := Target;
    end;
end;

function TWordDocument.GetSections: TWordSections;
var
  Story: TWordStory;
  I: Integer;
  Sect: TXmlNode;
  Last: TWordSection;

  procedure Add(Para: Integer; Node: TXmlNode);
  begin
    Last := ReadSection(Node, Last);
    Last.LastPara := Para;
    SetLength(FSections, Length(FSections) + 1);
    FSections[High(FSections)] := Last;
  end;

begin
  Story := Body;
  if FSectionRoot <> Story.FRoot then
  begin
    FSectionRoot := Story.FRoot;
    FSections := nil;
    Last := Default(TWordSection);
    for I := 0 to Story.Count - 1 do
    begin
      Sect := ChildOf(Story.Paras[I].Node.Child('w:pPr'), 'w:sectPr');
      if (Sect <> nil) and (Story.Paras[I].Host.Cell = nil) then
        Add(I, Sect);
    end;
    if (FSections = nil) or (Last.LastPara < Story.Count - 1) or
      (Story.Top.Node.Child('w:sectPr') <> nil) then
      Add(Story.Count - 1, Story.Top.Node.Child('w:sectPr'));
  end;
  Result := FSections;
end;

function TWordDocument.SectionOf(Para: Integer): Integer;
var
  List: TWordSections;
begin
  List := GetSections;
  for Result := 0 to High(List) do
    if Para <= List[Result].LastPara then
      Exit;
  Result := High(List);
end;

{ The w:sectPr of a section, which belongs to the change then }
function TWordDocument.OwnSection(Index: Integer): TXmlNode;
var
  List: TWordSections;
  Top, Holder: TXmlNode;
begin
  List := GetSections;
  if (Index < High(List)) or (List[Index].Node <> nil) and
    (Body.Top.Node.Child('w:sectPr') <> List[Index].Node) then
  begin
    Holder := OwnProps(OwnPara(List[Index].LastPara));
    Result := Holder.Child('w:sectPr');
    ForgetContent(FStory.Paras[List[Index].LastPara].Node);
  end
  else
  begin
    Top := OwnHost(Body.Top);
    Holder := Top;
    Result := Top.Child('w:sectPr');
    if Result = nil then
    begin
      Result := FPool.NewElement('w:sectPr', []);
      Result.Stamp := FStep;
      AddNode(Top.Items, Result);
    end;
  end;
  if Result.Stamp <> FStep then
  begin
    Holder.Items[Holder.IndexOf(Result)] := CopyTree(Result);
    Result := Holder.Child('w:sectPr');
  end;
  Result.ItemsChanged := True;
  FSectionRoot := nil;
end;

{ Sections are in the body, wherever the caret is. }
procedure TWordDocument.InBody(out Story: TWordStory);
begin
  Story := FStory;
  FStory := Body;
end;

procedure TWordDocument.FormatSection(Index: Integer; const Changes: array of TWordPropChange);
var
  Story: TWordStory;
  I, J: Integer;
  Node: TXmlNode;
begin
  BeginEdit;
  try
    InBody(Story);
    try
      for I := 0 to High(GetSections) do
        if (Index < 0) or (I = Index) then
        begin
          Node := OwnSection(I);
          for J := 0 to High(Changes) do
            ChangeProp(Node, Changes[J], SectPrOrder);
        end;
    finally
      FStory := Story;
    end;
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.InsertSectionBreak(const Start: string);
var
  Index: Integer;
  Node, PPr: TXmlNode;
begin
  if (FStory.Kind <> wtBody) or (FStory.CellOf(FCaret.Para) <> nil) then Exit;
  BeginEdit;
  try
    DeleteSelection;
    Index := SectionOf(FCaret.Para);
    Node := GetSections[Index].Node;
    if Node <> nil then
      Node := CopyTree(Node)
    else
      Node := FPool.NewElement('w:sectPr', []);
    BreakAt(FCaret, nil);
    PPr := OwnProps(OwnPara(FCaret.Para));
    PutProp(PPr, Node, PPrOrder);
    ForgetContent(FStory.Paras[FCaret.Para].Node);
    FSectionRoot := nil;
    { How a section begins is said at its own end. }
    FormatSection(Index + 1, [SetProp('w:type', ['w:val', Start])]);
    FCaret := WordPlace(FCaret.Para + 1, 0);
    FAnchor := FCaret;
  finally
    EndEdit;
  end;
end;

function TWordDocument.OpenHeader(Section: Integer; Header: Boolean;
  Kind: TWordHeaderKind): TWordStory;
const
  Kinds: array[TWordHeaderKind] of string = ('default', 'first', 'even');
var
  Name, Tag, Id: string;
  Story: TWordStory;
  Root, Para, Node, Reference: TXmlNode;
  I: Integer;
  What: TWordStoryKind;
begin
  What := wtFooter;
  Tag := 'footer';
  Name := GetSections[Section].Footers[Kind];
  if Header then
  begin
    What := wtHeader;
    Tag := 'header';
    Name := GetSections[Section].Headers[Kind];
  end;
  if Name = '' then
  begin
    BeginEdit;
    try
      Root := FPool.NewElement(IfThen(Header, 'w:hdr', 'w:ftr'), WordNamespaces);
      Para := FPool.NewElement('w:p', []);
      AddNode(Root.Items, Para);
      Name := FPackage.AddXmlPart(FolderOf(FPackage.MainName) + Tag + '%d.xml',
        ContentBase + Tag + '+xml', Root);
      Id := FPackage.AddRelation(FPackage.MainName, Tag, Name);
      { It is for all sections from the first one that has none. }
      InBody(Story);
      try
        I := Section;
        while (I > 0) and (Header and (GetSections[I - 1].Headers[Kind] = '') or
          not Header and (GetSections[I - 1].Footers[Kind] = '')) do
          Dec(I);
        Node := OwnSection(I);
        Reference := FPool.NewElement('w:' + Tag + 'Reference', [WordNamespaces[2],
          WordNamespaces[3], 'w:type', Kinds[Kind], 'r:id', Id]);
        InsertNode(Node.Items, 0, Reference);
      finally
        FStory := Story;
      end;
    finally
      EndEdit;
    end;
  end;
  Result := PartStory(What, Name);
end;

procedure TWordDocument.ChangeSettings(const Name: string; Value: Boolean);
var
  Part: string;
  Root: TXmlNode;
  At: Integer;
begin
  Part := FPackage.RelatedPart(FPackage.MainName, 'settings');
  if (Part = '') or not FPackage.Has(Part) then
  begin
    Part := FPackage.AddXmlPart(FolderOf(FPackage.MainName) + 'settings.xml',
      ContentBase + 'settings+xml',
      FPool.NewElement('w:settings', [WordNamespaces[0], WordNamespaces[1]]));
    FPackage.AddRelation(FPackage.MainName, 'settings', Part);
  end;
  Root := FPool.Copy(FPackage.Root(Part));
  Root.ItemsChanged := True;
  RemoveNamed(Root, Name);
  if Value then
  begin
    { These come right behind the settings of the view. }
    At := 0;
    while (At <= High(Root.Items)) and ((Root.Items[At].Kind <> xnElement) or
      AnsiMatchStr(Root.Items[At].Name, ['w:writeProtection', 'w:view', 'w:zoom',
      'w:removePersonalInformation', 'w:removeDateAndTime', 'w:doNotDisplayPageBoundaries',
      'w:displayBackgroundShape', 'w:printPostScriptOverText', 'w:printFractionalCharacterWidth',
      'w:printFormsData', 'w:embedTrueTypeFonts', 'w:embedSystemFonts', 'w:saveSubsetFonts',
      'w:saveFormsData', 'w:mirrorMargins', 'w:alignBordersAndEdges', 'w:bordersDoNotSurroundHeader',
      'w:bordersDoNotSurroundFooter', 'w:gutterAtTop', 'w:hideSpellingErrors',
      'w:hideGrammaticalErrors', 'w:activeWritingStyle', 'w:proofState', 'w:formsDesign',
      'w:attachedTemplate', 'w:linkStyles', 'w:stylePaneFormatFilter', 'w:stylePaneSortMethod',
      'w:documentType', 'w:mailMerge', 'w:revisionView'])) do
      Inc(At);
    if Name = 'w:evenAndOddHeaders' then
      while (At <= High(Root.Items)) and ((Root.Items[At].Kind <> xnElement) or
        AnsiMatchStr(Root.Items[At].Name, ['w:trackRevisions', 'w:doNotTrackMoves',
        'w:doNotTrackFormatting', 'w:documentProtection', 'w:autoFormatOverride',
        'w:styleLockTheme', 'w:styleLockQFSet', 'w:defaultTabStop', 'w:autoHyphenation',
        'w:consecutiveHyphenLimit', 'w:hyphenationZone', 'w:doNotHyphenateCaps', 'w:showEnvelope',
        'w:summaryLength', 'w:clickAndTypeStyle', 'w:defaultTableStyle'])) do
        Inc(At);
    InsertNode(Root.Items, At, FPool.NewElement(Name, []));
  end;
  FPackage.SetRoot(Part, Root);
  Reread;
end;

procedure TWordDocument.SetTrack(Value: Boolean);
begin
  if Value = FTrack then Exit;
  BeginEdit;
  try
    ChangeSettings('w:trackRevisions', Value);
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.SetEvenOdd(Value: Boolean);
begin
  if Value = FEvenOdd then Exit;
  BeginEdit;
  try
    ChangeSettings('w:evenAndOddHeaders', Value);
  finally
    EndEdit;
  end;
end;

{ Search }

function FoldCase(const Text: string; MatchCase: Boolean): string;
begin
  Result := Text;
  { Only letters that take the same room }
  if not MatchCase then
    Result := LowerCase(Text);
end;

function LastPosIn(const Part, Text: string; Before: Integer): Integer;
begin
  for Result := Min(Before - Length(Part), Length(Text) - Length(Part) + 1) downto 1 do
    if Copy(Text, Result, Length(Part)) = Part then
      Exit;
  Result := 0;
end;

function TWordDocument.FindText(const Text: string; const From: TWordPlace; MatchCase: Boolean;
  out First, Behind: TWordPlace; Backwards: Boolean): Boolean;
var
  Wanted, Line: string;
  I, Index, At: Integer;
begin
  Result := False;
  First := From;
  Behind := From;
  Wanted := FoldCase(Text, MatchCase);
  if Wanted = '' then Exit;
  for I := 0 to FStory.Count do
  begin
    if Backwards then
      Index := (From.Para - I + FStory.Count * 2) mod FStory.Count
    else
      Index := (From.Para + I) mod FStory.Count;
    Line := FoldCase(FStory.Text(Index), MatchCase);
    if Backwards then
      if I = 0 then
        At := LastPosIn(Wanted, Line, From.Offset + 1)
      else
        At := LastPosIn(Wanted, Line, MaxInt)
    else if I = 0 then
      At := PosEx(Wanted, Line, From.Offset + 1)
    else
      At := Pos(Wanted, Line);
    if At = 0 then Continue;
    First := WordPlace(Index, At - 1);
    Behind := WordPlace(Index, At - 1 + Length(Wanted));
    Exit(True);
  end;
end;

function TWordDocument.CountText(const Text: string; MatchCase: Boolean): Integer;
var
  Wanted, Line: string;
  I, At: Integer;
begin
  Result := 0;
  Wanted := FoldCase(Text, MatchCase);
  if Wanted = '' then Exit;
  for I := 0 to FStory.Count - 1 do
  begin
    Line := FoldCase(FStory.Text(I), MatchCase);
    At := Pos(Wanted, Line);
    while At > 0 do
    begin
      Inc(Result);
      At := PosEx(Wanted, Line, At + Length(Wanted));
    end;
  end;
end;

function TWordDocument.ReplaceAll(const Text, Replacement: string; MatchCase: Boolean): Integer;
var
  Wanted, Line: string;
  I, At: Integer;
  Para: TXmlNode;
begin
  Result := 0;
  Wanted := FoldCase(Text, MatchCase);
  if CountText(Text, MatchCase) = 0 then Exit;
  BeginEdit;
  try
    FPending := nil;
    for I := 0 to FStory.Count - 1 do
    begin
      Line := FoldCase(FStory.Text(I), MatchCase);
      At := LastPosIn(Wanted, Line, MaxInt);
      while At > 0 do
      begin
        Para := OwnPara(I);
        { The new letters look like those that they are for. }
        InsertLetters(Para, At - 1 + Length(Wanted), Replacement);
        DeleteLetters(Para, At - 1, At - 1 + Length(Wanted));
        Inc(Result);
        At := LastPosIn(Wanted, Line, At);
      end;
    end;
    FAnchor := FCaret;
  finally
    EndEdit;
  end;
end;

function TWordDocument.Headings: TWordHeadings;
var
  Story: TWordStory;
  I, Level: Integer;
  Text: string;
begin
  Result := nil;
  Story := Body;
  for I := 0 to Story.Count - 1 do
  begin
    Level := FStyles.HeadingOf(Story.Paras[I].Node.Child('w:pPr'));
    if Level = 0 then Continue;
    Text := Trim(PlainText(Story.Content(I), 0, MaxInt));
    if Text = '' then Continue;
    if Marker(Story, I).Text <> '' then
      Text := Marker(Story, I).Text + ' ' + Text;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)].Para := I;
    Result[High(Result)].Level := Level;
    Result[High(Result)].Text := StringReplace(Text, #10, ' ', [rfReplaceAll]);
  end;
end;

{ Changes that others can see }

const
  OldLooks: array[0..6] of string = ('w:rPrChange', 'w:pPrChange', 'w:tblPrChange',
    'w:trPrChange', 'w:tcPrChange', 'w:sectPrChange', 'w:tblGridChange');

function IsNewMark(const Name: string): Boolean;
begin
  Result := (Name = 'w:ins') or (Name = 'w:moveTo');
end;

function IsOldMark(const Name: string): Boolean;
begin
  Result := (Name = 'w:del') or (Name = 'w:moveFrom');
end;

function TWordDocument.HasChanges: Boolean;

  function Inside(Node: TXmlNode): Boolean;
  var
    Item: TXmlNode;
  begin
    for Item in Node.Items do
      if (Item.Kind = xnElement) and (IsNewMark(Item.Name) or IsOldMark(Item.Name) or
        AnsiMatchStr(Item.Name, OldLooks) or Inside(Item)) then
        Exit(True);
    Result := False;
  end;

begin
  { Looked for once after each change }
  if (FMarkedVersion <> FVersion) or (FMarkedNode <> FStory.Top.Node) then
  begin
    FMarkedVersion := FVersion;
    FMarkedNode := FStory.Top.Node;
    FIsMarked := Inside(FMarkedNode);
  end;
  Result := FIsMarked;
end;

{ Settles everything inside of an element that belongs to the change. True when something was
  changed. }
function TWordDocument.ResolveInside(Node: TXmlNode; Accept: Boolean): Boolean;
var
  I, J: Integer;
  Item, Fresh, Row, Next: TXmlNode;
  Joins: array of TXmlNode;

  procedure Drop;
  begin
    RemoveNodes(Node.Items, I, 1);
    Result := True;
  end;

  { The end of a paragraph: what is inside of its w:pPr/w:rPr }
  function EndGoes(Para: TXmlNode): Boolean;
  begin
    Result := EndMark(Para, 'w:ins') and not Accept or EndMark(Para, 'w:del') and Accept or
      EndMark(Para, 'w:moveTo') and not Accept or EndMark(Para, 'w:moveFrom') and Accept;
  end;

begin
  Result := False;
  Joins := nil;
  for Item in Node.Items do
    if (Item.Name = 'w:p') and EndGoes(Item) then
    begin
      SetLength(Joins, Length(Joins) + 1);
      Joins[High(Joins)] := Item;
    end;
  I := 0;
  while I <= High(Node.Items) do
  begin
    Item := Node.Items[I];
    if Item.Kind <> xnElement then
    begin
      Inc(I);
      Continue;
    end;
    if (Copy(Item.Name, 1, 10) = 'w:moveFrom') and (Item.Name <> 'w:moveFrom') or
      (Copy(Item.Name, 1, 8) = 'w:moveTo') and (Item.Name <> 'w:moveTo') then
    begin
      { The ends of what was moved }
      Drop;
      Continue;
    end;
    if IsNewMark(Item.Name) or IsOldMark(Item.Name) then
    begin
      Drop;
      { Marks without anything inside belong to a paragraph or a row. }
      if (Node.Name = 'w:rPr') or (Node.Name = 'w:trPr') then Continue;
      if IsNewMark(Item.Name) = Accept then
        for J := 0 to High(Item.Items) do
          InsertNode(Node.Items, I + J, Item.Items[J]);
      { What came out is looked at in the next turns. }
      Continue;
    end;
    if (Item.Name = 'w:delText') or (Item.Name = 'w:delInstrText') then
    begin
      Fresh := FPool.NewElement(IfThen(Item.Name = 'w:delText', 'w:t', 'w:instrText'), []);
      SetItemText(FPool, Fresh, ItemText(Item));
      Node.Items[I] := Fresh;
      Result := True;
      Inc(I);
      Continue;
    end;
    if AnsiMatchStr(Item.Name, OldLooks) then
    begin
      Drop;
      if Accept or (Item.Child = nil) then Continue;
      { The old look is all inside. The mark of the paragraph and the section stay. }
      Fresh := Item.Child;
      Row := Node.Child('w:rPr');
      Next := Node.Child('w:sectPr');
      Node.Items := Copy(Fresh.Items);
      if Node.Name = 'w:pPr' then
      begin
        if Row <> nil then
          PutProp(Node, Row, PPrOrder);
        if Next <> nil then
          PutProp(Node, Next, PPrOrder);
      end;
      I := 0;
      Continue;
    end;
    if (Item.Name = 'w:tr') and (Item.Child('w:trPr') <> nil) and
      ((Item.Child('w:trPr').Child('w:ins') <> nil) and not Accept or
      (Item.Child('w:trPr').Child('w:del') <> nil) and Accept) then
    begin
      Drop;
      Continue;
    end;
    if ResolveInside(Item, Accept) then
      Result := True;
    Inc(I);
  end;
  for J := High(Joins) downto 0 do
  begin
    I := Node.IndexOf(Joins[J]);
    if I < 0 then Continue;
    Next := nil;
    for Item in Copy(Node.Items, I + 1, MaxInt) do
      if (Next = nil) and (Item.Kind = xnElement) then
        Next := Item;
    if (Next = nil) or (Next.Name <> 'w:p') then Continue;
    for Item in Next.Items do
      if Item.Name <> 'w:pPr' then
        AddNode(Joins[J].Items, Item);
    if (Next.Child('w:pPr') <> nil) and (Next.Child('w:pPr').Child('w:sectPr') <> nil) then
      PutProp(PropsOf(Joins[J], 'w:pPr'), Next.Child('w:pPr').Child('w:sectPr'), PPrOrder);
    Joins[J].ItemsChanged := True;
    RemoveNodes(Node.Items, Node.IndexOf(Next), 1);
    Result := True;
  end;
  if Result then
    Node.ItemsChanged := True;
end;

procedure TWordDocument.ResolveSelected(Accept: Boolean);
var
  I, First, Last, Behind: Integer;
  Host, Some, Item: TXmlNode;
begin
  First := SelectionStart.Para;
  Last := SelectionEnd.Para;
  BeginEdit;
  try
    if FStory.Paras[First].Host = FStory.Paras[Last].Host then
    begin
      { Together, because paragraphs whose ends go away become one }
      Host := OwnHost(FStory.Paras[First].Host);
      Behind := Host.IndexOf(FStory.Paras[Last].Node) + 1;
      if (Behind <= High(Host.Items)) and (Host.Items[Behind].Name = 'w:p') then
        Inc(Behind);
      Some := FPool.NewElement('x', []);
      I := Host.IndexOf(FStory.Paras[First].Node);
      while Behind > I do
      begin
        Dec(Behind);
        Item := Host.Items[Behind];
        RemoveNodes(Host.Items, Behind, 1);
        if (Item.Kind = xnElement) and (Item.Stamp <> FStep) then
          Item := CopyTree(Item);
        InsertNode(Some.Items, 0, Item);
      end;
      ResolveInside(Some, Accept);
      for Item in Some.Items do
      begin
        ForgetContent(Item);
        InsertNode(Host.Items, I, Item);
        Inc(I);
      end;
    end
    else
      for I := First to Last do
        ResolveInside(OwnPara(I), Accept);
    Rebuild;
    FAnchor := Place(First, 0);
    FCaret := FAnchor;
  finally
    EndEdit;
  end;
end;

procedure TWordDocument.ResolveAll(Accept: Boolean);
var
  I: Integer;
  Root: TXmlNode;
begin
  BeginEdit;
  try
    for I := 0 to High(FPackage.Parts) do
      if (FPackage.Parts[I].Root <> nil) and
        AnsiMatchStr(FPackage.Parts[I].Root.Name, ['w:document', 'w:hdr', 'w:ftr', 'w:footnotes',
        'w:endnotes']) then
      begin
        Root := CopyTree(FPackage.Parts[I].Root);
        if ResolveInside(Root, Accept) then
          FPackage.SetRoot(FPackage.Parts[I].Name, Root);
      end;
    Reread;
    if FStory.Count = 0 then
    begin
      InsertNode(OwnHost(FStory.Top).Items, 0, FPool.NewElement('w:p', []));
      Rebuild;
    end;
  finally
    EndEdit;
  end;
end;

{ Copies with their look }

function TWordDocument.CopyBlocks: string;
var
  First, Behind: TWordPlace;
  Host, Item, Copied: TXmlNode;
  I, A, B: Integer;
  Track: Boolean;

  procedure Add(Index, A, B: Integer);
  begin
    Copied := CopyTree(FStory.Paras[Index].Node);
    if B < Length(FStory.Text(Index)) then
      DeleteLetters(Copied, B, MaxInt);
    DeleteLetters(Copied, 0, A);
    Result := Result + Copied.Write;
  end;

begin
  Result := '';
  if not HasSelection then Exit;
  First := SelectionStart;
  Behind := SelectionEnd;
  Track := FTrack;
  FTrack := False;
  try
    if First.Para = Behind.Para then
      Add(First.Para, First.Offset, Behind.Offset)
    else if FStory.Paras[First.Para].Host = FStory.Paras[Behind.Para].Host then
    begin
      Host := FStory.Paras[First.Para].Host.Node;
      A := Host.IndexOf(FStory.Paras[First.Para].Node);
      B := Host.IndexOf(FStory.Paras[Behind.Para].Node);
      Add(First.Para, First.Offset, MaxInt);
      for I := A + 1 to B - 1 do
      begin
        Item := Host.Items[I];
        if (Item.Name = 'w:p') or (Item.Name = 'w:tbl') then
          Result := Result + Item.Write;
      end;
      Add(Behind.Para, 0, Behind.Offset);
    end;
  finally
    FTrack := Track;
  end;
  if Result <> '' then
    Result := '<x>' + Result + '</x>';
end;

{ What must be there only once stays with the original. }
procedure CleanCopy(Node: TXmlNode);
var
  I: Integer;
  Name: string;
begin
  Node.RemoveAttribute('w14:paraId');
  for I := High(Node.Items) downto 0 do
  begin
    if Node.Items[I].Kind <> xnElement then Continue;
    Name := Node.Items[I].Name;
    if (Copy(Name, 1, 10) = 'w:bookmark') or (Copy(Name, 1, 9) = 'w:comment') or
      (Name = 'w:sectPr') then
    begin
      RemoveNodes(Node.Items, I, 1);
      Node.ItemsChanged := True;
    end
    else
      CleanCopy(Node.Items[I]);
    if (I <= High(Node.Items)) and (Node.Items[I].TagChanged or Node.Items[I].ItemsChanged) then
      Node.ItemsChanged := True;
  end;
end;

procedure TWordDocument.PasteBlocks(const Xml: string);
var
  Top, Item, Host, Para: TXmlNode;
  Runs: TXmlNodes;
  First, At, I, Count: Integer;
  OldLength: Integer;
begin
  BeginEdit;
  try
    DeleteSelection;
    Top := FPool.Parse(Xml);
    CleanCopy(Top);
    First := FCaret.Para;
    if (Length(Top.Items) = 1) and (Top.Items[0].Name = 'w:p') then
    begin
      Runs := nil;
      for Item in Top.Items[0].Items do
        if Item.Name <> 'w:pPr' then
          AddNode(Runs, Item);
      OldLength := Length(FStory.Text(First));
      InsertRuns(OwnPara(First), FCaret.Offset, Runs);
      Inc(FCaret.Offset, Length(FStory.Text(First)) - OldLength);
      FAnchor := FCaret;
      Exit;
    end;
    BreakAt(FCaret, nil);
    Para := OwnPara(First);
    Host := OwnHost(FStory.Paras[First].Host);
    At := Host.IndexOf(Para);
    for I := 0 to High(Top.Items) do
      InsertNode(Host.Items, At + 1 + I, Top.Items[I]);
    Count := FStory.Count;
    Rebuild;
    Count := FStory.Count - Count;
    { The first and the last paragraph go on with what is around them. }
    if Top.Items[High(Top.Items)].Name = 'w:p' then
    begin
      FCaret := Place(First + Count, MaxInt);
      JoinNext(First + Count);
    end
    else
      FCaret := WordPlace(First + Count + 1, 0);
    if Top.Items[0].Name = 'w:p' then
    begin
      if FCaret.Para = First + 1 then
        Inc(FCaret.Offset, Length(FStory.Text(First)));
      JoinNext(First);
      Dec(FCaret.Para);
    end;
    FAnchor := FCaret;
  finally
    EndEdit;
  end;
end;

end.
