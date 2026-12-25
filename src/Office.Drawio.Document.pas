{ Diagrams as files: opening, editing with undo, and saving. From format.ts, file.ts, model.ts and
  write.ts of packages/drawio-model.

  A page is not changed after it is made. An edit makes a new page that shares all cells that stay
  as they are, so undoing is going back to the old pages, and what nobody touched is saved byte
  for byte as it was read. }
unit Office.Drawio.Document;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Contnrs, Office.Drawio.Xml, Office.Drawio.Style;

type
  TDiagramFormat = (dfNone, dfDrawio, dfDio, dfSvg, dfPng, dfVisio);

  { Why a file cannot be opened }
  TDiagramProblem = (dpUnsupported,
    { A picture without the diagram that it was made from }
    dpNoOriginal, dpBrokenPicture, dpNotXml, dpBrokenPage, dpNoDiagram);

  EDiagramFile = class(Exception)
  private
    FProblem: TDiagramProblem;
  public
    constructor Create(AProblem: TDiagramProblem; const Detail: string);
    property Problem: TDiagramProblem read FProblem;
  end;

  TDiagramPoint = record
    X, Y: Double;
  end;
  TDiagramPoints = array of TDiagramPoint;

  TCellKind = (ckOther, ckVertex, ckEdge);

  TCellIds = array of string;

  { One cell as its XML has it. It belongs to its node, and is only read. }
  TDiagramCell = class
  private
    FLook: TCellStyle;
    function GetLook: TCellStyle;
    procedure ReadGeometry(Geometry: TXmlNode);
  public
    { The mxCell, and the element right below the root: the same, or one around it that has the
      id and the label }
    Cell, Outer: TXmlNode;
    Id, Parent, Value, Style, Source, Target: string;
    Kind: TCellKind;
    X, Y, Width, Height: Double;
    { X and Y are parts of the size of the parent, or of the length of the line. }
    Relative: Boolean;
    OffsetX, OffsetY: Double;
    HasSourcePoint, HasTargetPoint: Boolean;
    SourcePoint, TargetPoint: TDiagramPoint;
    Points: TDiagramPoints;
    Visible, Collapsed, Connectable: Boolean;
    Link: string;
    constructor Create(AOuter, ACell: TXmlNode);
    destructor Destroy; override;
    { The label without its tags }
    function Text: string;
    { What the style comes to }
    property Look: TCellStyle read GetLook;
  end;

  TDiagramPage = class
  private
    FCells: TList;
    FIndex: TStringList;
    { The place of each cell among the nodes }
    FPlaces: array of Integer;
    procedure Read;
    { After cells were added, moved or taken out }
    procedure Forget;
    function GetCell(Index: Integer): TDiagramCell;
    function GetCount: Integer;
  public
    Id, Name: string;
    { The <diagram> element, or nil for a page that was added and for a file without one }
    Element: TXmlNode;
    Compressed: Boolean;
    Model, Root: TXmlNode;
    { What is below the root now }
    Nodes: TXmlNodes;
    { The nodes or the model are not those that were read. }
    Changed: Boolean;
    Renamed: Boolean;
    { For a page that was added: the space before its model }
    Space: string;
    destructor Destroy; override;
    function IndexOf(const CellId: string): Integer;
    { nil when there is none }
    function Find(const CellId: string): TDiagramCell;
    { Whether the cell is a layer: something below the root cell }
    function IsLayer(Cell: TDiagramCell): Boolean;
    { The layer that new cells go to }
    function DefaultLayer: string;
    { The cells right below this one, in the order in which they are drawn }
    function ChildrenOf(const CellId: string): TCellIds;
    function ModelNumber(const Name: string; Default: Double): Double;
    property Count: Integer read GetCount;
    property Cells[Index: Integer]: TDiagramCell read GetCell; default;
  end;
  TDiagramPages = array of TDiagramPage;

  TDiagramDocument = class
  private type
    TState = record
      Pages: TDiagramPages;
      Index: Integer;
      Selection: TCellIds;
    end;
  private
    FBytes: TBytes;
    FEditDepth: Integer;
    FFormat: TDiagramFormat;
    FHasMark: Boolean;
    FIndex: Integer;
    FNodes: TXmlNodes;
    FOnChange: TNotifyEvent;
    { All pages that ever were. The nodes belong to the pool. }
    FOwned: TObjectList;
    FPages, FOpened, FSaved: TDiagramPages;
    FPool: TXmlPool;
    FRedo, FUndo: array of TState;
    FRoot: TXmlNode;
    FStart: TState;
    { The page that this edit has made already }
    FOwn: TDiagramPage;
    FUsed: TStringList;
    { The place of the cell that is being changed }
    FAt: Integer;
    function GetPage: TDiagramPage;
    function GetPageCount: Integer;
    function GetPageAt(AIndex: Integer): TDiagramPage;
    function GetModified: Boolean;
    procedure SetPageIndex(Value: Integer);
    procedure Announce;
    procedure KnowIds;
    { Takes the page in front over to the edit }
    function OwnPage: TDiagramPage;
    procedure ReadXml(const Xml: string);
    function ReadPage(AElement: TXmlNode): TDiagramPage;
    procedure MakeRoot(APage: TDiagramPage);
    { A copy of the cell that may be changed. Inside is the mxCell. Settle ends the change. }
    function OwnCell(const Id: string; out Inside: TXmlNode): TXmlNode;
    function OwnGeometry(Inside: TXmlNode): TXmlNode;
    procedure Settle(Outer, Inside: TXmlNode);
    procedure SetPoint(Geometry: TXmlNode; const Role: string; X, Y: Double);
    procedure RemovePoint(Geometry: TXmlNode; const Role: string);
    procedure AddCellNode(Node, Inside: TXmlNode);
    { The nodes of these cells with the space before them, taken out of the page }
    function TakeOut(APage: TDiagramPage; const Ids: TCellIds): TXmlNodes;
    function SpaceForCells: string;
    { These with all that is below them, in the order of the page }
    function WithInside(APage: TDiagramPage; const Ids: TCellIds): TCellIds;
    function PageXml(APage: TDiagramPage): string;
    function CompressesNew: Boolean;
  public
    { What is selected. It comes back with undoing. }
    Selection: TCellIds;
    constructor Create;
    destructor Destroy; override;
    constructor CreateNew(const PageName: string);
    { Raises EDiagramFile }
    constructor CreateFrom(const FileName: string; const Data: TBytes);
    { The XML as it is saved }
    function ToXml: string;
    { For .drawio and .dio. The same bytes when nothing was changed. }
    function ToBytes: TBytes;
    procedure MarkSaved;

    { Edits between the two are undone together. }
    procedure BeginEdit;
    procedure EndEdit;
    { Leaves the edit as if it had not begun }
    procedure CancelEdit;
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    procedure Undo;
    procedure Redo;

    { A name that no cell and no page has: s1, e1, page-1 }
    function NewId(const Prefix: string): string;
    { The layer that new cells go to. An empty page gets one. }
    function NeedLayer: string;
    { Each of these is an edit of the page in front. Cells that are not there are left out. }
    function AddVertex(const Parent, Value, Style: string; X, Y, Width, Height: Double;
      const Id: string = ''): string;
    function AddEdge(const Parent, Value, Style, Source, Target: string;
      const Id: string = ''): string;
    procedure SetValue(const Id, Value: string);
    procedure SetStyle(const Id, Style: string);
    procedure SetBox(const Id: string; X, Y, Width, Height: Double);
    procedure SetPlace(const Id: string; X, Y: Double);
    procedure SetOffset(const Id: string; X, Y: Double);
    procedure SetCollapsed(const Id: string; Value: Boolean);
    { Folds a cell or opens it, and gives it the size that it had then. Width and Height are for
      one that has none yet. }
    procedure Fold(const Id: string; Value: Boolean; Width, Height: Double);
    { Below another cell, on top of what is there }
    procedure SetParent(const Id, Parent: string);
    { An end of a line: at a cell, or free at a point }
    procedure Connect(const Id: string; AtSource: Boolean; const Cell: string);
    procedure SetEnd(const Id: string; AtSource: Boolean; X, Y: Double);
    procedure SetPoints(const Id: string; const Points: TDiagramPoints);
    { Before all others with the same parent, or behind them }
    procedure Reorder(const Id: string; ToFront: Boolean);
    { Without what is below them, and without lines that end there }
    procedure RemoveCells(const Ids: TCellIds);
    { Copies cells from any page, with new ids. The result has the ids of those in Ids. }
    function CopyCells(From: TDiagramPage; const Ids: TCellIds; const Parent: string;
      DX, DY: Double): TCellIds;
    { Cells as draw.io has them on the clipboard }
    function CellsToXml(const Ids: TCellIds): string;
    { Returns nothing when the text is no diagram }
    function PasteXml(const Xml, Parent: string; DX, DY: Double): TCellIds;
    procedure SetModelAttribute(const Name, Value: string);

    function AddPage(const Name: string): Integer;
    { With the same cells }
    function DuplicatePage(const Name: string): Integer;
    { The last page stays. }
    procedure RemovePage(Index: Integer);
    procedure RenamePage(Index: Integer; const Name: string);

    property Format: TDiagramFormat read FFormat write FFormat;
    property Page: TDiagramPage read GetPage;
    property PageCount: Integer read GetPageCount;
    property PageIndex: Integer read FIndex write SetPageIndex;
    property Pages[Index: Integer]: TDiagramPage read GetPageAt; default;
    property Modified: Boolean read GetModified;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

function DiagramFormatOf(const FileName: string): TDiagramFormat;
{ Gets the XML of draw.io out of a file. Raises EDiagramFile. }
function ExtractDiagram(const FileName: string; const Data: TBytes; out HasMark: Boolean): string;
{ A PNG with the XML inside, for a file .drawio.png }
function PutIntoPng(const Png: TBytes; const Xml: string): TBytes;
function DiagramPoint(X, Y: Double): TDiagramPoint;
function HasId(const Ids: TCellIds; const Id: string): Boolean;
procedure AddId(var Ids: TCellIds; const Id: string);

implementation

uses
  Office.Numbers, Office.ZipGate, Office.ZipArchive;

const
  Mark = #$EF#$BB#$BF;
  NewModel = '<mxGraphModel grid="1" gridSize="10" guides="1" tooltips="1" connect="1" ' +
    'arrows="1" fold="1" page="1" pageScale="1" pageWidth="827" pageHeight="1169" math="0" ' +
    'shadow="0">';

function DiagramPoint(X, Y: Double): TDiagramPoint;
begin
  Result.X := X;
  Result.Y := Y;
end;

function HasId(const Ids: TCellIds; const Id: string): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Ids) do
    if Ids[I] = Id then Exit(True);
  Result := False;
end;

procedure AddId(var Ids: TCellIds; const Id: string);
begin
  SetLength(Ids, Length(Ids) + 1);
  Ids[High(Ids)] := Id;
end;

constructor EDiagramFile.Create(AProblem: TDiagramProblem; const Detail: string);
begin
  inherited Create(Detail);
  FProblem := AProblem;
end;

{ Formats }

function DiagramFormatOf(const FileName: string): TDiagramFormat;

  function EndsWith(const Name, Ending: string): Boolean;
  begin
    Result := (Length(Name) >= Length(Ending)) and
      (Copy(Name, Length(Name) - Length(Ending) + 1, MaxInt) = Ending);
  end;

var
  Name: string;
begin
  Name := LowerCase(FileName);
  if EndsWith(Name, '.drawio.svg') then
    Result := dfSvg
  else if EndsWith(Name, '.drawio.png') then
    Result := dfPng
  else if EndsWith(Name, '.drawio') then
    Result := dfDrawio
  else if EndsWith(Name, '.dio') then
    Result := dfDio
  else if EndsWith(Name, '.vsdx') then
    Result := dfVisio
  else
    Result := dfNone;
end;

function WithoutMark(const Text: string; out HasMark: Boolean): string;
begin
  HasMark := Copy(Text, 1, 3) = Mark;
  Result := Text;
  if HasMark then
    Delete(Result, 1, 3);
end;

{ What is inside a picture: the XML, or this escaped as an address, or base64 of either }
function DecodeInside(const Content: string): string;
var
  Bytes: TBytes;
  Text: string;
begin
  Text := Trim(Content);
  if Copy(Text, 1, 1) = '<' then Exit(Text);
  if Copy(Text, 1, 1) = '%' then Exit(DecodeUri(Text));
  if not DecodeBase64(Text, Bytes) then
    raise EXmlError.Create('no base64');
  Text := TextOfBytes(Bytes);
  if Copy(Text, 1, 1) = '%' then Exit(DecodeUri(Text));
  if (Copy(TrimLeft(Text), 1, 1) = '<') and IsValidUtf8(Text) then Exit(Text);
  raise EXmlError.Create('no diagram');
end;

function BigEndian(const Data: TBytes; At: Integer): Int64;
begin
  Result := Int64(Data[At]) shl 24 or Data[At + 1] shl 16 or Data[At + 2] shl 8 or Data[At + 3];
end;

const
  PngBegins: array[0..7] of Byte = ($89, $50, $4E, $47, $0D, $0A, $1A, $0A);

function IsPng(const Data: TBytes): Boolean;
var
  I: Integer;
begin
  Result := Length(Data) >= 8;
  if Result then
    for I := 0 to 7 do
      if Data[I] <> PngBegins[I] then Exit(False);
end;

function PngText(const Data: TBytes): string;

  procedure Broken;
  begin
    raise EDiagramFile.Create(dpBrokenPicture, 'the file is not a readable PNG');
  end;

  function Inflate(const Deflated: string): string;
  var
    Bytes: TBytes;
    Seen: Int64;
    Crc: LongWord;
  begin
    if (Length(Deflated) < 7) or (Ord(Deflated[1]) and 15 <> 8) then
      raise EXmlError.Create('no zlib');
    if InflateRaw(@Deflated[3], Length(Deflated) - 6, 512 * 1024 * 1024, True, Bytes, Seen,
      Crc) <> irOk then
      raise EXmlError.Create('broken');
    Result := TextOfBytes(Bytes);
  end;

var
  At, Size, Ends: Int64;
  Kind, Body, Key: string;
  Compressed: Boolean;
begin
  if not IsPng(Data) then
    Broken;
  At := 8;
  while At + 8 <= Length(Data) do
  begin
    Size := BigEndian(Data, At);
    if At + 12 + Size > Length(Data) then
      Broken;
    SetString(Kind, PChar(@Data[At + 4]), 4);
    if (Kind = 'tEXt') or (Kind = 'zTXt') or (Kind = 'iTXt') then
    begin
      SetString(Body, PChar(@Data[At + 8]), Size);
      Ends := Pos(#0, Body);
      Key := Copy(Body, 1, Ends - 1);
      if (Key = 'mxfile') or (Key = 'mxGraphModel') then
      begin
        if Kind = 'tEXt' then Exit(Copy(Body, Ends + 1, MaxInt));
        if Kind = 'zTXt' then Exit(Inflate(Copy(Body, Ends + 2, MaxInt)));
        { A flag, the method, the language and the key in that language come first. }
        Compressed := Copy(Body, Ends + 1, 1) = #1;
        Ends := Pos(#0, Body, Ends + 3);
        if Ends > 0 then
          Ends := Pos(#0, Body, Ends + 1);
        if Ends = 0 then
          Broken;
        Result := Copy(Body, Ends + 1, MaxInt);
        if Compressed then
          Result := Inflate(Result);
        if not IsValidUtf8(Result) then
          raise EXmlError.Create('no UTF-8');
        Exit;
      end;
    end;
    if Kind = 'IEND' then Break;
    Inc(At, 12 + Size);
  end;
  raise EDiagramFile.Create(dpNoOriginal, 'the PNG has no draw.io diagram inside');
end;

function PutIntoPng(const Png: TBytes; const Xml: string): TBytes;
var
  Chunk, Body: TBytes;
  Size, Crc: LongWord;
  At: Int64;
  I: Integer;
begin
  if not IsPng(Png) then
    raise EDiagramFile.Create(dpBrokenPicture, 'no PNG');
  { After the head, which has to come first }
  At := 8 + 12 + BigEndian(Png, 8);
  Body := BytesOfText('tEXtmxfile'#0 + EncodeUri(Xml));
  Size := Length(Body) - 4;
  Crc := Crc32Of(Body);
  SetLength(Chunk, 4);
  for I := 0 to 3 do
    Chunk[I] := Size shr (24 - I * 8) and $FF;
  SetLength(Result, Length(Png) + Length(Body) + 8);
  Move(Png[0], Result[0], At);
  Move(Chunk[0], Result[At], 4);
  Move(Body[0], Result[At + 4], Length(Body));
  for I := 0 to 3 do
    Result[At + 4 + Length(Body) + I] := Crc shr (24 - I * 8) and $FF;
  Move(Png[At], Result[At + 8 + Length(Body)], Length(Png) - At);
end;

function ExtractDiagram(const FileName: string; const Data: TBytes; out HasMark: Boolean): string;
var
  Text, Content: string;
  Pool: TXmlPool;
  Root: TXmlNode;
begin
  HasMark := False;
  Text := TextOfBytes(Data);
  case DiagramFormatOf(FileName) of
    dfDrawio, dfDio:
      begin
        if not IsValidUtf8(Text) then
          raise EDiagramFile.Create(dpNotXml, 'the file is not UTF-8 text');
        Result := WithoutMark(Text, HasMark);
      end;
    dfSvg:
      begin
        if not IsValidUtf8(Text) then
          raise EDiagramFile.Create(dpNotXml, 'the SVG is not UTF-8 text');
        Content := '';
        Pool := TXmlPool.Create;
        try
          try
            Root := Pool.Parse(WithoutMark(Text, HasMark));
          except
            on E: EXmlError do
              raise EDiagramFile.Create(dpNotXml, 'the SVG is not XML: ' + E.Message);
          end;
          HasMark := False;
          if Root.Name = 'svg' then
            Content := Root.Attribute('content');
        finally
          Pool.Free;
        end;
        if Trim(Content) = '' then
          raise EDiagramFile.Create(dpNoOriginal, 'the SVG has no draw.io diagram inside');
        try
          Result := DecodeInside(Content);
        except
          on E: EXmlError do
            raise EDiagramFile.Create(dpBrokenPage,
              'the diagram inside the SVG cannot be decoded');
        end;
      end;
    dfPng:
      try
        Result := DecodeInside(PngText(Data));
      except
        on E: EXmlError do
          raise EDiagramFile.Create(dpBrokenPage, 'the diagram inside the PNG cannot be decoded');
      end;
  else
    raise EDiagramFile.Create(dpUnsupported, 'the file is not a diagram');
  end;
end;

{ TDiagramCell }

function NumberOf(Node: TXmlNode; const Name: string): Double;
begin
  ReadNumber(Trim(Node.Attribute(Name)), Result);
end;

constructor TDiagramCell.Create(AOuter, ACell: TXmlNode);
var
  I: Integer;
begin
  inherited Create;
  Outer := AOuter;
  Cell := ACell;
  Id := Outer.Attribute('id');
  Parent := Cell.Attribute('parent');
  Style := Cell.Attribute('style');
  Source := Cell.Attribute('source');
  Target := Cell.Attribute('target');
  if Outer = Cell then
    Value := Cell.Attribute('value')
  else
  begin
    Value := Outer.Attribute('label');
    Link := Outer.Attribute('link');
  end;
  if Cell.Attribute('vertex') = '1' then
    Kind := ckVertex
  else if Cell.Attribute('edge') = '1' then
    Kind := ckEdge;
  Visible := Cell.Attribute('visible', '1') <> '0';
  Connectable := Cell.Attribute('connectable', '1') <> '0';
  Collapsed := Cell.Attribute('collapsed') = '1';
  for I := 0 to High(Cell.Items) do
    if (Cell.Items[I].Kind = xnElement) and (Cell.Items[I].Name = 'mxGeometry') and
      (Cell.Items[I].Attribute('as', 'geometry') = 'geometry') then
    begin
      ReadGeometry(Cell.Items[I]);
      Break;
    end;
end;

destructor TDiagramCell.Destroy;
begin
  FLook.Free;
  inherited Destroy;
end;

procedure TDiagramCell.ReadGeometry(Geometry: TXmlNode);
var
  Item, Inside: TXmlNode;
  Role: string;
  I, J: Integer;
begin
  X := NumberOf(Geometry, 'x');
  Y := NumberOf(Geometry, 'y');
  Width := NumberOf(Geometry, 'width');
  Height := NumberOf(Geometry, 'height');
  Relative := Geometry.Attribute('relative') = '1';
  for I := 0 to High(Geometry.Items) do
  begin
    Item := Geometry.Items[I];
    if Item.Kind <> xnElement then Continue;
    Role := Item.Attribute('as');
    if Item.Name = 'mxPoint' then
    begin
      if Role = 'offset' then
      begin
        OffsetX := NumberOf(Item, 'x');
        OffsetY := NumberOf(Item, 'y');
      end
      else if Role = 'sourcePoint' then
      begin
        HasSourcePoint := True;
        SourcePoint := DiagramPoint(NumberOf(Item, 'x'), NumberOf(Item, 'y'));
      end
      else if Role = 'targetPoint' then
      begin
        HasTargetPoint := True;
        TargetPoint := DiagramPoint(NumberOf(Item, 'x'), NumberOf(Item, 'y'));
      end;
    end
    else if (Item.Name = 'Array') and (Role = 'points') then
      for J := 0 to High(Item.Items) do
      begin
        Inside := Item.Items[J];
        if (Inside.Kind <> xnElement) or (Inside.Name <> 'mxPoint') then Continue;
        SetLength(Points, Length(Points) + 1);
        Points[High(Points)] := DiagramPoint(NumberOf(Inside, 'x'), NumberOf(Inside, 'y'));
      end;
  end;
end;

function TDiagramCell.GetLook: TCellStyle;
begin
  if FLook = nil then
    FLook := TCellStyle.Create(Style, Kind = ckEdge);
  Result := FLook;
end;

function TDiagramCell.Text: string;
begin
  Result := LabelToText(Value, HasHtmlLabel(Style));
end;

{ TDiagramPage }

destructor TDiagramPage.Destroy;
begin
  FCells.Free;
  FIndex.Free;
  inherited Destroy;
end;

function InsideOf(Outer: TXmlNode): TXmlNode;
begin
  Result := nil;
  if Outer.Kind <> xnElement then Exit;
  if Outer.Name = 'mxCell' then
    Result := Outer
  else if (Outer.Name = 'UserObject') or (Outer.Name = 'object') then
    Result := Outer.Child('mxCell');
end;

procedure TDiagramPage.Read;
var
  Inside: TXmlNode;
  I: Integer;
begin
  if FCells <> nil then Exit;
  FCells := TList.Create;
  FIndex := TStringList.Create;
  FIndex.CaseSensitive := True;
  FIndex.UseLocale := False;
  SetLength(FPlaces, Length(Nodes));
  for I := 0 to High(Nodes) do
  begin
    Inside := InsideOf(Nodes[I]);
    if (Inside = nil) or not Nodes[I].Has('id') then Continue;
    if Nodes[I].Extra = nil then
      Nodes[I].Extra := TDiagramCell.Create(Nodes[I], Inside);
    FPlaces[FCells.Count] := I;
    FIndex.AddObject(TDiagramCell(Nodes[I].Extra).Id, TObject(PtrInt(FCells.Count)));
    FCells.Add(Nodes[I].Extra);
  end;
  SetLength(FPlaces, FCells.Count);
  FIndex.Sorted := True;
end;

procedure TDiagramPage.Forget;
begin
  FreeAndNil(FCells);
  FreeAndNil(FIndex);
end;

function TDiagramPage.GetCell(Index: Integer): TDiagramCell;
begin
  Read;
  Result := TDiagramCell(FCells[Index]);
end;

function TDiagramPage.GetCount: Integer;
begin
  Read;
  Result := FCells.Count;
end;

function TDiagramPage.IndexOf(const CellId: string): Integer;
var
  At: Integer;
begin
  Read;
  Result := -1;
  if (CellId <> '') and FIndex.Find(CellId, At) then
    Result := PtrInt(FIndex.Objects[At]);
end;

function TDiagramPage.Find(const CellId: string): TDiagramCell;
var
  Index: Integer;
begin
  Index := IndexOf(CellId);
  Result := nil;
  if Index >= 0 then
    Result := TDiagramCell(FCells[Index]);
end;

function TDiagramPage.IsLayer(Cell: TDiagramCell): Boolean;
var
  Above: TDiagramCell;
begin
  Above := Find(Cell.Parent);
  Result := (Above <> nil) and (Above.Parent = '') and (Above.Kind = ckOther) and
    (Cell.Kind = ckOther);
end;

function TDiagramPage.DefaultLayer: string;
var
  I: Integer;
begin
  for I := 0 to Count - 1 do
    if IsLayer(Cells[I]) and Cells[I].Visible then Exit(Cells[I].Id);
  for I := 0 to Count - 1 do
    if IsLayer(Cells[I]) then Exit(Cells[I].Id);
  Result := '';
end;

function TDiagramPage.ChildrenOf(const CellId: string): TCellIds;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to Count - 1 do
    if Cells[I].Parent = CellId then
      AddId(Result, Cells[I].Id);
end;

function TDiagramPage.ModelNumber(const Name: string; Default: Double): Double;
begin
  if not ReadNumber(Model.Attribute(Name), Result) then
    Result := Default;
end;

{ TDiagramDocument: opening }

constructor TDiagramDocument.Create;
begin
  inherited Create;
  FPool := TXmlPool.Create;
  FOwned := TObjectList.Create(True);
  FFormat := dfDrawio;
end;

destructor TDiagramDocument.Destroy;
begin
  FUsed.Free;
  FOwned.Free;
  FPool.Free;
  inherited Destroy;
end;

constructor TDiagramDocument.CreateNew(const PageName: string);
begin
  Create;
  ReadXml('<mxfile>'#10'  <diagram id="page-1" name="' + EscapeAttribute(PageName) + '">'#10 +
    '    ' + NewModel + #10'      <root>'#10'        <mxCell id="0" />'#10 +
    '        <mxCell id="1" parent="0" />'#10'      </root>'#10'    </mxGraphModel>'#10 +
    '  </diagram>'#10'</mxfile>'#10);
end;

constructor TDiagramDocument.CreateFrom(const FileName: string; const Data: TBytes);
begin
  Create;
  FFormat := DiagramFormatOf(FileName);
  ReadXml(ExtractDiagram(FileName, Data, FHasMark));
  FBytes := Copy(Data);
end;

procedure TDiagramDocument.MakeRoot(APage: TDiagramPage);
begin
  APage.Root := APage.Model.Child('root');
  if APage.Root = nil then
  begin
    APage.Root := FPool.NewElement('root', []);
    APage.Model := FPool.Copy(APage.Model);
    AppendElement(FPool, APage.Model.Items, APage.Root);
    APage.Model.ItemsChanged := True;
  end;
  APage.Nodes := APage.Root.Items;
end;

function TDiagramDocument.ReadPage(AElement: TXmlNode): TDiagramPage;
var
  Text: string;
  Inside: TXmlNode;
  I, Elements: Integer;
begin
  Result := TDiagramPage.Create;
  FOwned.Add(Result);
  Result.Element := AElement;
  Inside := AElement.Child;
  if Inside <> nil then
  begin
    Elements := 0;
    for I := 0 to High(AElement.Items) do
      if AElement.Items[I].Kind = xnElement then
        Inc(Elements);
    if (Elements > 1) or (Inside.Name <> 'mxGraphModel') then
      raise EDiagramFile.Create(dpNoDiagram, SysUtils.Format('a page holds <%s>, not <mxGraphModel>',
        [Inside.Name]));
    Result.Model := Inside;
  end
  else
  begin
    Text := AElement.Text;
    if Text = '' then
      Result.Model := FPool.Parse('<mxGraphModel><root></root></mxGraphModel>')
    else
    begin
      Result.Compressed := True;
      try
        Text := UnpackPage(Text);
      except
        on E: EXmlError do
          raise EDiagramFile.Create(dpBrokenPage, 'a compressed page cannot be decoded: ' +
            E.Message);
      end;
      try
        Result.Model := FPool.Parse(Text);
      except
        on E: EXmlError do
          raise EDiagramFile.Create(dpNotXml, 'the page is not XML: ' + E.Message);
      end;
      if Result.Model.Name <> 'mxGraphModel' then
        raise EDiagramFile.Create(dpNoDiagram, SysUtils.Format('the page holds <%s>, not <mxGraphModel>',
        [Result.Model.Name]));
    end;
  end;
  MakeRoot(Result);
end;

procedure TDiagramDocument.ReadXml(const Xml: string);
var
  Page: TDiagramPage;
  Taken: TStringList;
  I, N: Integer;
begin
  try
    FRoot := FPool.Parse(Xml, FNodes);
  except
    on E: EXmlError do
      raise EDiagramFile.Create(dpNotXml, 'the file is not XML: ' + E.Message);
  end;
  if FRoot.Name = 'mxGraphModel' then
  begin
    Page := TDiagramPage.Create;
    FOwned.Add(Page);
    Page.Model := FRoot;
    Page.Id := 'page-1';
    Page.Name := 'Page-1';
    MakeRoot(Page);
    SetLength(FPages, 1);
    FPages[0] := Page;
  end
  else if FRoot.Name = 'mxfile' then
  begin
    for I := 0 to High(FRoot.Items) do
      if (FRoot.Items[I].Kind = xnElement) and (FRoot.Items[I].Name = 'diagram') then
      begin
        SetLength(FPages, Length(FPages) + 1);
        FPages[High(FPages)] := ReadPage(FRoot.Items[I]);
      end;
    if FPages = nil then
      raise EDiagramFile.Create(dpNoDiagram, 'the diagram has no pages');
    { Pages without an id get one, that is not written into the file. }
    Taken := TStringList.Create;
    try
      Taken.CaseSensitive := True;
      for I := 0 to High(FPages) do
        if FPages[I].Element.Has('id') then
          Taken.Add(FPages[I].Element.Attribute('id'));
      for I := 0 to High(FPages) do
      begin
        FPages[I].Name := FPages[I].Element.Attribute('name', 'Page-' + IntToStr(I + 1));
        if FPages[I].Element.Has('id') then
          FPages[I].Id := FPages[I].Element.Attribute('id')
        else
        begin
          N := I + 1;
          while Taken.IndexOf('page-' + IntToStr(N)) >= 0 do
            Inc(N);
          FPages[I].Id := 'page-' + IntToStr(N);
          Taken.Add(FPages[I].Id);
        end;
      end;
    finally
      Taken.Free;
    end;
  end
  else
    raise EDiagramFile.Create(dpNoDiagram, SysUtils.Format('the XML is <%s>, not a draw.io diagram',
        [FRoot.Name]));
  FOpened := Copy(FPages);
  FSaved := FOpened;
end;

{ Saving }

function TDiagramDocument.CompressesNew: Boolean;
var
  I: Integer;
begin
  if FRoot.Name <> 'mxfile' then Exit(False);
  if FRoot.Attribute('compressed') = 'true' then Exit(True);
  for I := 0 to High(FOpened) do
    if not FOpened[I].Compressed then Exit(False);
  Result := True;
end;

function TDiagramDocument.PageXml(APage: TDiagramPage): string;
var
  NewRoot, ModelNode: TXmlNode;
begin
  if not APage.Changed then Exit(APage.Model.Write);
  NewRoot := FPool.Copy(APage.Root);
  NewRoot.Items := APage.Nodes;
  NewRoot.ItemsChanged := True;
  ModelNode := FPool.Copy(APage.Model);
  ModelNode.Items := Copy(ModelNode.Items);
  ModelNode.Items[ModelNode.IndexOf(APage.Root)] := NewRoot;
  ModelNode.ItemsChanged := True;
  Result := ModelNode.Write;
end;

function SamePages(const First, Second: TDiagramPages): Boolean;
var
  I: Integer;
begin
  Result := Length(First) = Length(Second);
  if Result then
    for I := 0 to High(First) do
      if First[I] <> Second[I] then Exit(False);
end;

function TDiagramDocument.ToXml: string;
var
  Root, Element: TXmlNode;
  Items: TXmlNodes;
  Elements: array of TXmlNode;
  Space: string;
  Known: TList;
  I, Slot: Integer;

  { The <diagram> of a page as it is now }
  function ElementOf(APage: TDiagramPage): TXmlNode;
  var
    J: Integer;
  begin
    if APage.Element = nil then
    begin
      Result := FPool.NewElement('diagram', ['id', APage.Id, 'name', APage.Name]);
      if (FRoot.Name = 'mxGraphModel') and (APage = FPages[0]) and (APage.Space = '') then
        AddNode(Result.Items, FPool.NewRaw(PageXml(APage), xnMarkup))
      else if CompressesNew then
        AddNode(Result.Items, FPool.NewRaw(PackPage(PageXml(APage))))
      else if APage.Space = '' then
        AddNode(Result.Items, FPool.NewRaw(PageXml(APage), xnMarkup))
      else
      begin
        AddNode(Result.Items, FPool.NewRaw(APage.Space));
        AddNode(Result.Items, FPool.NewRaw(PageXml(APage), xnMarkup));
        AddNode(Result.Items, FPool.NewRaw(Copy(APage.Space, 1, Length(APage.Space) - 2)));
      end;
      Exit;
    end;
    Result := APage.Element;
    if APage.Renamed then
    begin
      Result := FPool.Copy(Result);
      Result.SetAttribute('name', APage.Name);
    end;
    if not APage.Changed then Exit;
    Result := FPool.Copy(Result);
    Result.ItemsChanged := True;
    if APage.Compressed then
    begin
      Result.Items := nil;
      AddNode(Result.Items, FPool.NewRaw(PackPage(PageXml(APage))));
    end
    else if Result.Child = nil then
    begin
      Result.Items := nil;
      AddNode(Result.Items, FPool.NewRaw(PageXml(APage), xnMarkup));
    end
    else
    begin
      Result.Items := Copy(Result.Items);
      for J := 0 to High(Result.Items) do
        if Result.Items[J].Kind = xnElement then
          Result.Items[J] := FPool.NewRaw(PageXml(APage), xnMarkup);
    end;
  end;

begin
  if SamePages(FPages, FOpened) then Exit(WriteNodes(FNodes));
  { A model alone stays alone as long as there is one page. }
  if (FRoot.Name = 'mxGraphModel') and (Length(FPages) = 1) and (FPages[0].Id = FOpened[0].Id) and
    (FPages[0].Name = FOpened[0].Name) then
  begin
    Items := Copy(FNodes);
    Items[IndexOfNode(Items, FRoot)] := FPool.NewRaw(PageXml(FPages[0]), xnMarkup);
    Exit(WriteNodes(Items));
  end;
  SetLength(Elements, Length(FPages));
  for I := 0 to High(FPages) do
    Elements[I] := ElementOf(FPages[I]);
  if FRoot.Name = 'mxGraphModel' then
  begin
    Root := FPool.NewElement('mxfile', []);
    Items := nil;
    for I := 0 to High(Elements) do
    begin
      AddNode(Root.Items, FPool.NewRaw(#10'  '));
      AddNode(Root.Items, Elements[I]);
    end;
    AddNode(Root.Items, FPool.NewRaw(#10));
    Exit(Root.Write + #10);
  end;
  { Pages that are gone leave with the space before them, and the others take the places in
    their order. }
  Root := FPool.Copy(FRoot);
  Root.ItemsChanged := True;
  Known := TList.Create;
  try
    for I := 0 to High(FPages) do
      if FPages[I].Element <> nil then
        Known.Add(FPages[I].Element);
    for I := High(FRoot.Items) downto 0 do
    begin
      Element := FRoot.Items[I];
      if (Element.Kind = xnElement) and (Element.Name = 'diagram') and
        (Known.IndexOf(Element) < 0) then
        RemoveElement(Root.Items, Element);
    end;
  finally
    Known.Free;
  end;
  Slot := 0;
  Root.Items := Copy(Root.Items);
  for I := 0 to High(Root.Items) do
    if (Root.Items[I].Kind = xnElement) and (Root.Items[I].Name = 'diagram') then
    begin
      Root.Items[I] := Elements[Slot];
      Inc(Slot);
    end;
  while Slot <= High(Elements) do
  begin
    Space := '';
    if Slot = 0 then
      Space := #10'  ';
    AppendElement(FPool, Root.Items, Elements[Slot], Space);
    Inc(Slot);
  end;
  Items := Copy(FNodes);
  Items[IndexOfNode(Items, FRoot)] := Root;
  Result := WriteNodes(Items);
end;

function TDiagramDocument.ToBytes: TBytes;
var
  Text: string;
begin
  if (FBytes <> nil) and (FFormat in [dfDrawio, dfDio]) and SamePages(FPages, FOpened) then
    Exit(Copy(FBytes));
  Text := ToXml;
  if FHasMark then
    Text := Mark + Text;
  Result := BytesOfText(Text);
end;

procedure TDiagramDocument.MarkSaved;
begin
  FSaved := Copy(FPages);
end;

function TDiagramDocument.GetModified: Boolean;
begin
  Result := not SamePages(FPages, FSaved);
end;

{ Pages and undoing }

function TDiagramDocument.GetPage: TDiagramPage;
begin
  Result := FPages[FIndex];
end;

function TDiagramDocument.GetPageAt(AIndex: Integer): TDiagramPage;
begin
  Result := FPages[AIndex];
end;

function TDiagramDocument.GetPageCount: Integer;
begin
  Result := Length(FPages);
end;

procedure TDiagramDocument.SetPageIndex(Value: Integer);
begin
  if (Value < 0) or (Value > High(FPages)) or (Value = FIndex) then Exit;
  FIndex := Value;
  FOwn := nil;
  Selection := nil;
end;

procedure TDiagramDocument.Announce;
begin
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

procedure TDiagramDocument.BeginEdit;
begin
  Inc(FEditDepth);
  if FEditDepth > 1 then Exit;
  KnowIds;
  FStart.Pages := Copy(FPages);
  FStart.Index := FIndex;
  FStart.Selection := Copy(Selection);
  FOwn := nil;
end;

procedure TDiagramDocument.EndEdit;
begin
  if FEditDepth = 0 then Exit;
  Dec(FEditDepth);
  if FEditDepth > 0 then Exit;
  FOwn := nil;
  if SamePages(FPages, FStart.Pages) then Exit;
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)] := FStart;
  FRedo := nil;
  Announce;
end;

procedure TDiagramDocument.CancelEdit;
begin
  if FEditDepth = 0 then Exit;
  FEditDepth := 0;
  FOwn := nil;
  FPages := FStart.Pages;
  FIndex := FStart.Index;
  Selection := FStart.Selection;
end;

function TDiagramDocument.CanUndo: Boolean;
begin
  Result := FUndo <> nil;
end;

function TDiagramDocument.CanRedo: Boolean;
begin
  Result := FRedo <> nil;
end;

procedure TDiagramDocument.Undo;
var
  Now: TState;
begin
  if FUndo = nil then Exit;
  Now.Pages := FPages;
  Now.Index := FIndex;
  Now.Selection := Selection;
  SetLength(FRedo, Length(FRedo) + 1);
  FRedo[High(FRedo)] := Now;
  Now := FUndo[High(FUndo)];
  SetLength(FUndo, Length(FUndo) - 1);
  FPages := Copy(Now.Pages);
  FIndex := Now.Index;
  Selection := Copy(Now.Selection);
  FOwn := nil;
  Announce;
end;

procedure TDiagramDocument.Redo;
var
  Now: TState;
begin
  if FRedo = nil then Exit;
  Now.Pages := FPages;
  Now.Index := FIndex;
  Now.Selection := Selection;
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)] := Now;
  Now := FRedo[High(FRedo)];
  SetLength(FRedo, Length(FRedo) - 1);
  FPages := Copy(Now.Pages);
  FIndex := Now.Index;
  Selection := Copy(Now.Selection);
  FOwn := nil;
  Announce;
end;

{ Editing cells }

function CopyOfPage(Old: TDiagramPage): TDiagramPage;
begin
  Result := TDiagramPage.Create;
  Result.Id := Old.Id;
  Result.Name := Old.Name;
  Result.Element := Old.Element;
  Result.Compressed := Old.Compressed;
  Result.Model := Old.Model;
  Result.Root := Old.Root;
  Result.Nodes := Copy(Old.Nodes);
  Result.Changed := Old.Changed;
  Result.Renamed := Old.Renamed;
  Result.Space := Old.Space;
end;

function TDiagramDocument.OwnPage: TDiagramPage;
begin
  if FOwn = nil then
  begin
    FOwn := CopyOfPage(FPages[FIndex]);
    FOwned.Add(FOwn);
    FPages := Copy(FPages);
    FPages[FIndex] := FOwn;
  end;
  FOwn.Changed := True;
  Result := FOwn;
end;

function TDiagramDocument.OwnCell(const Id: string; out Inside: TXmlNode): TXmlNode;
var
  APage: TDiagramPage;
  Old: TDiagramCell;
  Index: Integer;
begin
  Inside := nil;
  Result := nil;
  Index := Page.IndexOf(Id);
  if Index < 0 then Exit;
  APage := OwnPage;
  Index := APage.IndexOf(Id);
  Old := APage[Index];
  Result := FPool.Copy(Old.Outer);
  Inside := Result;
  if Old.Outer <> Old.Cell then
  begin
    Inside := FPool.Copy(Old.Cell);
    Result.Items[Result.IndexOf(Old.Cell)] := Inside;
    Result.ItemsChanged := True;
  end;
  APage.Nodes[APage.FPlaces[Index]] := Result;
  FAt := Index;
end;

procedure TDiagramDocument.Settle(Outer, Inside: TXmlNode);
begin
  Outer.Extra := TDiagramCell.Create(Outer, Inside);
  FOwn.FCells[FAt] := Outer.Extra;
end;

function TDiagramDocument.OwnGeometry(Inside: TXmlNode): TXmlNode;
var
  I: Integer;
begin
  for I := 0 to High(Inside.Items) do
    if (Inside.Items[I].Kind = xnElement) and (Inside.Items[I].Name = 'mxGeometry') and
      (Inside.Items[I].Attribute('as', 'geometry') = 'geometry') then
    begin
      Result := FPool.Copy(Inside.Items[I]);
      Inside.Items[I] := Result;
      Inside.ItemsChanged := True;
      Exit;
    end;
  Result := FPool.NewElement('mxGeometry', ['as', 'geometry']);
  AppendElement(FPool, Inside.Items, Result);
  Inside.ItemsChanged := True;
end;

{ Points inside a geometry have a role: "sourcePoint", "targetPoint" or "offset". }
procedure TDiagramDocument.SetPoint(Geometry: TXmlNode; const Role: string; X, Y: Double);
var
  Point: TXmlNode;
  I: Integer;
begin
  Geometry.ItemsChanged := True;
  for I := 0 to High(Geometry.Items) do
    if (Geometry.Items[I].Kind = xnElement) and (Geometry.Items[I].Attribute('as') = Role) then
    begin
      Point := FPool.Copy(Geometry.Items[I]);
      Point.SetAttribute('x', DoubleToJsonText(X));
      Point.SetAttribute('y', DoubleToJsonText(Y));
      Geometry.Items[I] := Point;
      Exit;
    end;
  Point := FPool.NewElement('mxPoint', ['x', DoubleToJsonText(X), 'y', DoubleToJsonText(Y),
    'as', Role]);
  AppendElement(FPool, Geometry.Items, Point);
end;

procedure TDiagramDocument.RemovePoint(Geometry: TXmlNode; const Role: string);
var
  I: Integer;
begin
  for I := High(Geometry.Items) downto 0 do
    if (Geometry.Items[I].Kind = xnElement) and (Geometry.Items[I].Attribute('as') = Role) then
    begin
      RemoveElement(Geometry.Items, Geometry.Items[I]);
      Geometry.ItemsChanged := True;
      Exit;
    end;
end;

procedure TDiagramDocument.SetValue(const Id, Value: string);
var
  Outer, Inside: TXmlNode;
begin
  if (Page.Find(Id) = nil) or (Page.Find(Id).Value = Value) then Exit;
  BeginEdit;
  Outer := OwnCell(Id, Inside);
  if Outer = Inside then
    Inside.SetAttribute('value', Value)
  else
    Outer.SetAttribute('label', Value);
  Settle(Outer, Inside);
  EndEdit;
end;

procedure TDiagramDocument.SetStyle(const Id, Style: string);
var
  Outer, Inside: TXmlNode;
begin
  if (Page.Find(Id) = nil) or (Page.Find(Id).Style = Style) then Exit;
  BeginEdit;
  Outer := OwnCell(Id, Inside);
  if Style = '' then
    Inside.RemoveAttribute('style')
  else
    Inside.SetAttribute('style', Style);
  Settle(Outer, Inside);
  EndEdit;
end;

procedure TDiagramDocument.SetCollapsed(const Id: string; Value: Boolean);
var
  Outer, Inside: TXmlNode;
begin
  if (Page.Find(Id) = nil) or (Page.Find(Id).Collapsed = Value) then Exit;
  BeginEdit;
  Outer := OwnCell(Id, Inside);
  if Value then
    Inside.SetAttribute('collapsed', '1')
  else
    Inside.RemoveAttribute('collapsed');
  Settle(Outer, Inside);
  EndEdit;
end;

{ An attribute that is not there and one that says 0 are the same place. }
procedure SetNumber(Node: TXmlNode; const Name: string; Value: Double);
var
  Old: Double;
begin
  if Node.Has(Name) and ReadNumber(Node.Attribute(Name), Old) and (Old = Value) then Exit;
  if not Node.Has(Name) and (Value = 0) then Exit;
  Node.SetAttribute(Name, DoubleToJsonText(Value));
end;

procedure TDiagramDocument.SetBox(const Id: string; X, Y, Width, Height: Double);
var
  Outer, Inside, Geometry: TXmlNode;
  Old: TDiagramCell;
begin
  Old := Page.Find(Id);
  if (Old = nil) or (Old.X = X) and (Old.Y = Y) and (Old.Width = Width) and
    (Old.Height = Height) then Exit;
  BeginEdit;
  Outer := OwnCell(Id, Inside);
  Geometry := OwnGeometry(Inside);
  SetNumber(Geometry, 'x', X);
  SetNumber(Geometry, 'y', Y);
  SetNumber(Geometry, 'width', Width);
  SetNumber(Geometry, 'height', Height);
  Settle(Outer, Inside);
  EndEdit;
end;

procedure TDiagramDocument.SetPlace(const Id: string; X, Y: Double);
var
  Old: TDiagramCell;
begin
  Old := Page.Find(Id);
  if Old <> nil then
    SetBox(Id, X, Y, Old.Width, Old.Height);
end;

procedure TDiagramDocument.SetOffset(const Id: string; X, Y: Double);
var
  Outer, Inside: TXmlNode;
begin
  if Page.Find(Id) = nil then Exit;
  BeginEdit;
  Outer := OwnCell(Id, Inside);
  SetPoint(OwnGeometry(Inside), 'offset', X, Y);
  Settle(Outer, Inside);
  EndEdit;
end;

procedure TDiagramDocument.Connect(const Id: string; AtSource: Boolean; const Cell: string);
var
  Outer, Inside: TXmlNode;
begin
  if (Page.Find(Id) = nil) or (Page.Find(Cell) = nil) then Exit;
  BeginEdit;
  Outer := OwnCell(Id, Inside);
  if AtSource then
    Inside.SetAttribute('source', Cell)
  else
    Inside.SetAttribute('target', Cell);
  Settle(Outer, Inside);
  EndEdit;
end;

procedure TDiagramDocument.SetEnd(const Id: string; AtSource: Boolean; X, Y: Double);
var
  Outer, Inside: TXmlNode;
begin
  if Page.Find(Id) = nil then Exit;
  BeginEdit;
  Outer := OwnCell(Id, Inside);
  if AtSource then
  begin
    Inside.RemoveAttribute('source');
    SetPoint(OwnGeometry(Inside), 'sourcePoint', X, Y);
  end
  else
  begin
    Inside.RemoveAttribute('target');
    SetPoint(OwnGeometry(Inside), 'targetPoint', X, Y);
  end;
  Settle(Outer, Inside);
  EndEdit;
end;

procedure TDiagramDocument.SetPoints(const Id: string; const Points: TDiagramPoints);
var
  Outer, Inside, Geometry, List: TXmlNode;
  I: Integer;
begin
  if (Page.Find(Id) = nil) or (Points = nil) and (Page.Find(Id).Points = nil) then Exit;
  BeginEdit;
  Outer := OwnCell(Id, Inside);
  Geometry := OwnGeometry(Inside);
  RemovePoint(Geometry, 'points');
  if Points <> nil then
  begin
    List := FPool.NewElement('Array', ['as', 'points']);
    for I := 0 to High(Points) do
      AddNode(List.Items, FPool.NewElement('mxPoint', ['x', DoubleToJsonText(Points[I].X),
        'y', DoubleToJsonText(Points[I].Y)]));
    AppendElement(FPool, Geometry.Items, List);
    Geometry.ItemsChanged := True;
  end;
  Settle(Outer, Inside);
  EndEdit;
end;

{ Adding, moving and removing cells }

{ What was there once is not given again, also when it is gone or was undone. }
function TDiagramDocument.NewId(const Prefix: string): string;
var
  N: Integer;
begin
  KnowIds;
  N := 1;
  while FUsed.IndexOf(Prefix + IntToStr(N)) >= 0 do
    Inc(N);
  Result := Prefix + IntToStr(N);
  FUsed.Add(Result);
end;

procedure TDiagramDocument.KnowIds;
var
  I, J: Integer;
begin
  if FUsed <> nil then Exit;
  FUsed := TStringList.Create;
  FUsed.CaseSensitive := True;
  FUsed.UseLocale := False;
  FUsed.Sorted := True;
  for I := 0 to High(FPages) do
  begin
    FUsed.Add(FPages[I].Id);
    for J := 0 to FPages[I].Count - 1 do
      FUsed.Add(FPages[I][J].Id);
  end;
end;

function TDiagramDocument.SpaceForCells: string;
var
  Last: Integer;
begin
  Last := LastElement(Page.Nodes);
  Result := '';
  if Last >= 0 then
    Result := SpaceBefore(Page.Nodes, Last);
end;

procedure TDiagramDocument.AddCellNode(Node, Inside: TXmlNode);
var
  APage: TDiagramPage;
begin
  APage := OwnPage;
  FUsed.Add(Node.Attribute('id'));
  { What the page knows of its cells stays right, so that many can be added. }
  APage.Read;
  AppendElement(FPool, APage.Nodes, Node);
  Node.Extra := TDiagramCell.Create(Node, Inside);
  SetLength(APage.FPlaces, APage.FCells.Count + 1);
  APage.FPlaces[APage.FCells.Count] := LastElement(APage.Nodes);
  APage.FIndex.AddObject(TDiagramCell(Node.Extra).Id, TObject(PtrInt(APage.FCells.Count)));
  APage.FCells.Add(Node.Extra);
end;

function TDiagramDocument.NeedLayer: string;
var
  Root: string;
  I: Integer;

  function Add(const Id, Prefix, Parent: string): string;
  var
    Node: TXmlNode;
  begin
    Result := Id;
    if Page.Find(Id) <> nil then
      Result := NewId(Prefix);
    Node := FPool.NewElement('mxCell', ['id', Result]);
    if Parent <> '' then
      Node.SetAttribute('parent', Parent);
    AddCellNode(Node, Node);
  end;

begin
  Result := Page.DefaultLayer;
  if Result <> '' then Exit;
  BeginEdit;
  Root := '';
  for I := 0 to Page.Count - 1 do
    if (Page[I].Kind = ckOther) and (Page[I].Parent = '') and (Root = '') then
      Root := Page[I].Id;
  if Root = '' then
    Root := Add('0', 'root', '');
  Result := Add('1', 'layer', Root);
  EndEdit;
end;

function TDiagramDocument.AddVertex(const Parent, Value, Style: string; X, Y, Width,
  Height: Double; const Id: string): string;
var
  Node, Geometry: TXmlNode;
  Space: string;
begin
  Result := Id;
  if Result = '' then
    Result := NewId('s');
  BeginEdit;
  Space := SpaceForCells;
  Node := FPool.NewElement('mxCell', ['id', Result, 'value', Value]);
  if Style <> '' then
    Node.SetAttribute('style', Style);
  Node.SetAttribute('vertex', '1');
  Node.SetAttribute('parent', Parent);
  Geometry := FPool.NewElement('mxGeometry', ['x', DoubleToJsonText(X), 'y',
    DoubleToJsonText(Y), 'width', DoubleToJsonText(Width), 'height', DoubleToJsonText(Height),
    'as', 'geometry']);
  if Space <> '' then
    AddNode(Node.Items, FPool.NewRaw(Space + '  '));
  AddNode(Node.Items, Geometry);
  if Space <> '' then
    AddNode(Node.Items, FPool.NewRaw(Space));
  AddCellNode(Node, Node);
  EndEdit;
end;

function TDiagramDocument.AddEdge(const Parent, Value, Style, Source, Target: string;
  const Id: string): string;
var
  Node, Geometry: TXmlNode;
  Space: string;
begin
  Result := Id;
  if Result = '' then
    Result := NewId('e');
  BeginEdit;
  Space := SpaceForCells;
  Node := FPool.NewElement('mxCell', ['id', Result, 'value', Value]);
  if Style <> '' then
    Node.SetAttribute('style', Style);
  Node.SetAttribute('edge', '1');
  Node.SetAttribute('parent', Parent);
  if Source <> '' then
    Node.SetAttribute('source', Source);
  if Target <> '' then
    Node.SetAttribute('target', Target);
  Geometry := FPool.NewElement('mxGeometry', ['relative', '1', 'as', 'geometry']);
  if Space <> '' then
    AddNode(Node.Items, FPool.NewRaw(Space + '  '));
  AddNode(Node.Items, Geometry);
  if Space <> '' then
    AddNode(Node.Items, FPool.NewRaw(Space));
  AddCellNode(Node, Node);
  EndEdit;
end;

function TDiagramDocument.WithInside(APage: TDiagramPage; const Ids: TCellIds): TCellIds;
var
  Marked: TStringList;
  I: Integer;
  Above: TDiagramCell;
  Steps: Integer;
begin
  Result := nil;
  Marked := TStringList.Create;
  try
    Marked.CaseSensitive := True;
    Marked.UseLocale := False;
    Marked.Sorted := True;
    for I := 0 to High(Ids) do
      Marked.Add(Ids[I]);
    for I := 0 to APage.Count - 1 do
    begin
      Above := APage[I];
      Steps := 0;
      { A broken file can have cells that lie in each other. }
      while (Above <> nil) and (Marked.IndexOf(Above.Id) < 0) and (Steps < 1000) do
      begin
        Above := APage.Find(Above.Parent);
        Inc(Steps);
      end;
      if (Above <> nil) and (Steps < 1000) then
        AddId(Result, APage[I].Id);
    end;
  finally
    Marked.Free;
  end;
end;

function TDiagramDocument.TakeOut(APage: TDiagramPage; const Ids: TCellIds): TXmlNodes;
var
  Kept: TXmlNodes;
  Gone: array of Boolean;
  I, Index, Count: Integer;
begin
  Result := nil;
  SetLength(Gone, Length(APage.Nodes));
  for I := 0 to High(Ids) do
  begin
    Index := APage.IndexOf(Ids[I]);
    if Index < 0 then Continue;
    Index := APage.FPlaces[Index];
    if (Index > 0) and (APage.Nodes[Index - 1].Kind = xnText) and
      (Trim(APage.Nodes[Index - 1].Raw) = '') then
    begin
      Gone[Index - 1] := True;
      AddNode(Result, APage.Nodes[Index - 1]);
    end;
    Gone[Index] := True;
    AddNode(Result, APage.Nodes[Index]);
  end;
  SetLength(Kept, Length(APage.Nodes));
  Count := 0;
  for I := 0 to High(Gone) do
    if not Gone[I] then
    begin
      Kept[Count] := APage.Nodes[I];
      Inc(Count);
    end;
  SetLength(Kept, Count);
  APage.Nodes := Kept;
  APage.Forget;
end;

procedure TDiagramDocument.RemoveCells(const Ids: TCellIds);
var
  All: TCellIds;
  APage: TDiagramPage;
  Each: TDiagramCell;
  Outer, Inside: TXmlNode;
  I: Integer;
  AtSource, AtTarget: Boolean;
begin
  All := WithInside(Page, Ids);
  if All = nil then Exit;
  BeginEdit;
  APage := OwnPage;
  TakeOut(APage, All);
  { Lines that ended there do not end at a cell that is gone. }
  for I := 0 to APage.Count - 1 do
  begin
    Each := APage[I];
    if Each.Kind <> ckEdge then Continue;
    AtSource := (Each.Source <> '') and HasId(All, Each.Source);
    AtTarget := (Each.Target <> '') and HasId(All, Each.Target);
    if not AtSource and not AtTarget then Continue;
    Outer := OwnCell(Each.Id, Inside);
    if AtSource then
      Inside.RemoveAttribute('source');
    if AtTarget then
      Inside.RemoveAttribute('target');
    Settle(Outer, Inside);
  end;
  EndEdit;
end;

procedure TDiagramDocument.Reorder(const Id: string; ToFront: Boolean);
var
  APage: TDiagramPage;
  Cell: TDiagramCell;
  Taken: TXmlNodes;
  Ids: TCellIds;
  Parent: string;
  I, Place: Integer;
begin
  Cell := Page.Find(Id);
  if Cell = nil then Exit;
  Parent := Cell.Parent;
  { Nothing to do when it is there already }
  Ids := Page.ChildrenOf(Parent);
  if ToFront and (Ids[High(Ids)] = Id) or not ToFront and (Ids[0] = Id) then Exit;
  BeginEdit;
  SetLength(Ids, 1);
  Ids[0] := Id;
  Ids := WithInside(Page, Ids);
  APage := OwnPage;
  Taken := TakeOut(APage, Ids);
  Place := LastElement(APage.Nodes) + 1;
  if not ToFront then
  begin
    I := APage.IndexOf(APage.ChildrenOf(Parent)[0]);
    Place := APage.FPlaces[I];
    if (Place > 0) and (APage.Nodes[Place - 1].Kind = xnText) then
      Dec(Place);
  end;
  for I := 0 to High(Taken) do
    InsertNode(APage.Nodes, Place + I, Taken[I]);
  APage.Forget;
  EndEdit;
end;

procedure TDiagramDocument.Fold(const Id: string; Value: Boolean; Width, Height: Double);
var
  Old: TDiagramCell;
  Outer, Inside, Geometry, Other: TXmlNode;
  X, Y, OldWidth, OldHeight: Double;
  I: Integer;
begin
  Old := Page.Find(Id);
  if (Old = nil) or (Old.Collapsed = Value) then Exit;
  X := Old.X;
  Y := Old.Y;
  OldWidth := Old.Width;
  OldHeight := Old.Height;
  BeginEdit;
  SetCollapsed(Id, Value);
  Outer := OwnCell(Id, Inside);
  Geometry := OwnGeometry(Inside);
  Other := nil;
  for I := 0 to High(Geometry.Items) do
    if Geometry.Items[I].Attribute('as') = 'alternateBounds' then
      Other := Geometry.Items[I];
  if Other <> nil then
  begin
    Width := NumberOf(Other, 'width');
    Height := NumberOf(Other, 'height');
    RemoveElement(Geometry.Items, Other);
  end;
  Other := FPool.NewElement('mxRectangle', ['x', DoubleToJsonText(X), 'y', DoubleToJsonText(Y),
    'width', DoubleToJsonText(OldWidth), 'height', DoubleToJsonText(OldHeight), 'as',
    'alternateBounds']);
  AppendElement(FPool, Geometry.Items, Other);
  Geometry.ItemsChanged := True;
  SetNumber(Geometry, 'width', Width);
  SetNumber(Geometry, 'height', Height);
  Settle(Outer, Inside);
  EndEdit;
end;

procedure TDiagramDocument.SetParent(const Id, Parent: string);
var
  Outer, Inside: TXmlNode;
begin
  if (Page.Find(Id) = nil) or (Page.Find(Id).Parent = Parent) then Exit;
  BeginEdit;
  Outer := OwnCell(Id, Inside);
  Inside.SetAttribute('parent', Parent);
  Settle(Outer, Inside);
  Reorder(Id, True);
  EndEdit;
end;

function TDiagramDocument.CopyCells(From: TDiagramPage; const Ids: TCellIds;
  const Parent: string; DX, DY: Double): TCellIds;
var
  All: TCellIds;
  NewIds: TCellIds;
  Cell: TDiagramCell;
  Node, Inside, Geometry, List, Point: TXmlNode;
  I, J, K: Integer;
  IsTop: Boolean;

  function NewIdOf(const Id: string): string;
  var
    N: Integer;
  begin
    for N := 0 to High(All) do
      if All[N] = Id then Exit(NewIds[N]);
    Result := '';
  end;

  procedure Relink(const Name, Id: string);
  begin
    if Id = '' then Exit;
    if NewIdOf(Id) = '' then
      Inside.RemoveAttribute(Name)
    else
      Inside.SetAttribute(Name, NewIdOf(Id));
  end;

begin
  Result := nil;
  All := WithInside(From, Ids);
  if All = nil then Exit;
  SetLength(NewIds, Length(All));
  for I := 0 to High(All) do
    if From.Find(All[I]).Kind = ckEdge then
      NewIds[I] := NewId('e')
    else
      NewIds[I] := NewId('s');
  BeginEdit;
  for I := 0 to High(All) do
  begin
    Cell := From.Find(All[I]);
    Node := FPool.Copy(Cell.Outer);
    Inside := Node;
    if Cell.Outer <> Cell.Cell then
    begin
      Inside := FPool.Copy(Cell.Cell);
      Node.Items[Node.IndexOf(Cell.Cell)] := Inside;
      Node.ItemsChanged := True;
    end;
    Node.SetAttribute('id', NewIds[I]);
    IsTop := NewIdOf(Cell.Parent) = '';
    if IsTop then
      Inside.SetAttribute('parent', Parent)
    else
      Inside.SetAttribute('parent', NewIdOf(Cell.Parent));
    Relink('source', Cell.Source);
    Relink('target', Cell.Target);
    if IsTop and ((DX <> 0) or (DY <> 0)) and not Cell.Relative or
      IsTop and (Cell.Kind = ckEdge) then
    begin
      Geometry := OwnGeometry(Inside);
      if Cell.Kind = ckVertex then
      begin
        SetNumber(Geometry, 'x', Cell.X + DX);
        SetNumber(Geometry, 'y', Cell.Y + DY);
      end
      else
      begin
        if Cell.HasSourcePoint then
          SetPoint(Geometry, 'sourcePoint', Cell.SourcePoint.X + DX, Cell.SourcePoint.Y + DY);
        if Cell.HasTargetPoint then
          SetPoint(Geometry, 'targetPoint', Cell.TargetPoint.X + DX, Cell.TargetPoint.Y + DY);
        for J := 0 to High(Geometry.Items) do
          if (Geometry.Items[J].Kind = xnElement) and
            (Geometry.Items[J].Attribute('as') = 'points') then
          begin
            List := FPool.Copy(Geometry.Items[J]);
            Geometry.Items[J] := List;
            Geometry.ItemsChanged := True;
            List.ItemsChanged := True;
            for K := 0 to High(List.Items) do
              if List.Items[K].Kind = xnElement then
              begin
                Point := FPool.Copy(List.Items[K]);
                SetNumber(Point, 'x', NumberOf(Point, 'x') + DX);
                SetNumber(Point, 'y', NumberOf(Point, 'y') + DY);
                List.Items[K] := Point;
              end;
          end;
      end;
    end;
    AddCellNode(Node, Inside);
    if HasId(Ids, All[I]) then
      AddId(Result, NewIds[I]);
  end;
  EndEdit;
end;

function TDiagramDocument.CellsToXml(const Ids: TCellIds): string;
var
  All: TCellIds;
  Cell: TDiagramCell;
  Node: TXmlNode;
  I: Integer;
begin
  All := WithInside(Page, Ids);
  Result := '<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>';
  for I := 0 to High(All) do
  begin
    Cell := Page.Find(All[I]);
    Node := Cell.Outer;
    if not HasId(All, Cell.Parent) then
      if Cell.Outer = Cell.Cell then
      begin
        Node := FPool.Copy(Node);
        Node.SetAttribute('parent', '1');
      end
      else
      begin
        Node := FPool.Copy(Node);
        Node.Items[Node.IndexOf(Cell.Cell)] := FPool.Copy(Cell.Cell);
        Node.Child('mxCell').SetAttribute('parent', '1');
        Node.ItemsChanged := True;
      end;
    Result := Result + Node.Write;
  end;
  Result := Result + '</root></mxGraphModel>';
end;

function TDiagramDocument.PasteXml(const Xml, Parent: string; DX, DY: Double): TCellIds;
var
  From: TDiagramPage;
  Root: TXmlNode;
  Text: string;
  Tops: TCellIds;
  I: Integer;
begin
  Result := nil;
  Text := Trim(Xml);
  From := nil;
  try
    if Copy(Text, 1, 1) = '%' then
      Text := DecodeUri(Text);
    if Copy(Text, 1, 1) <> '<' then Exit;
    Root := FPool.Parse(Text);
    if Root.Name = 'mxfile' then
      Root := Root.Child('diagram')
    else if Root.Name = 'mxGraphModel' then
    begin
      From := TDiagramPage.Create;
      FOwned.Add(From);
      From.Model := Root;
      MakeRoot(From);
    end;
    if Root = nil then Exit;
    if Root.Name = 'diagram' then
      From := ReadPage(Root);
  except
    on EXmlError do Exit;
    on EDiagramFile do Exit;
  end;
  if From = nil then Exit;
  Tops := nil;
  for I := 0 to From.Count - 1 do
    if (From[I].Kind <> ckOther) and ((From.Find(From[I].Parent) = nil) or
      (From.Find(From[I].Parent).Kind = ckOther)) then
      AddId(Tops, From[I].Id);
  Result := CopyCells(From, Tops, Parent, DX, DY);
end;

procedure TDiagramDocument.SetModelAttribute(const Name, Value: string);
var
  APage: TDiagramPage;
begin
  if Page.Model.Has(Name) and (Page.Model.Attribute(Name) = Value) then Exit;
  BeginEdit;
  APage := OwnPage;
  APage.Model := FPool.Copy(APage.Model);
  APage.Model.SetAttribute(Name, Value);
  EndEdit;
end;

{ Editing pages }

function TDiagramDocument.AddPage(const Name: string): Integer;
var
  APage, Last: TDiagramPage;
  Space: string;

  { With the same space before them as the pages have, a model gets lines of its own. }
  function Line(Depth: Integer): string;
  begin
    Result := '';
    if Space <> '' then
      Result := Space + StringOfChar(' ', Depth * 2);
  end;

begin
  BeginEdit;
  Last := FPages[High(FPages)];
  Space := '';
  if Last.Element <> nil then
    Space := SpaceBefore(FRoot.Items, FRoot.IndexOf(Last.Element))
  else if FRoot.Name = 'mxGraphModel' then
    Space := #10'  '
  else if Last.Space <> '' then
    Space := Copy(Last.Space, 1, Length(Last.Space) - 2);
  APage := TDiagramPage.Create;
  FOwned.Add(APage);
  APage.Id := NewId('page-');
  APage.Name := Name;
  if Space <> '' then
    APage.Space := Space + '  ';
  Space := APage.Space;
  if CompressesNew then
    Space := '';
  APage.Model := FPool.Parse(NewModel + Line(1) + '<root>' + Line(2) + '<mxCell id="0" />' +
    Line(2) + '<mxCell id="1" parent="0" />' + Line(1) + '</root>' + Line(0) +
    '</mxGraphModel>');
  MakeRoot(APage);
  SetLength(FPages, Length(FPages) + 1);
  FPages[High(FPages)] := APage;
  Result := High(FPages);
  FOwn := nil;
  FIndex := Result;
  Selection := nil;
  EndEdit;
end;

function TDiagramDocument.DuplicatePage(const Name: string): Integer;
var
  From, New: TDiagramPage;
  I: Integer;
begin
  BeginEdit;
  From := Page;
  Result := AddPage(Name);
  { The ids may be there on another page as well, but draw.io gives new ones, too. }
  New := OwnPage;
  New.Model := From.Model;
  New.Root := From.Root;
  New.Nodes := Copy(From.Nodes);
  New.Forget;
  { It stands behind the page that it was made from. }
  for I := High(FPages) downto 1 do
    if FPages[I - 1] = From then
      Break
    else
    begin
      FPages[I] := FPages[I - 1];
      FPages[I - 1] := New;
      Result := I - 1;
    end;
  FIndex := Result;
  EndEdit;
end;

procedure TDiagramDocument.RemovePage(Index: Integer);
var
  I: Integer;
begin
  if (Length(FPages) < 2) or (Index < 0) or (Index > High(FPages)) then Exit;
  BeginEdit;
  FPages := Copy(FPages);
  for I := Index to High(FPages) - 1 do
    FPages[I] := FPages[I + 1];
  SetLength(FPages, Length(FPages) - 1);
  if (FIndex > Index) or (FIndex > High(FPages)) then
    Dec(FIndex);
  FOwn := nil;
  Selection := nil;
  EndEdit;
end;

procedure TDiagramDocument.RenamePage(Index: Integer; const Name: string);
var
  New: TDiagramPage;
begin
  if (Index < 0) or (Index > High(FPages)) or (FPages[Index].Name = Name) then Exit;
  BeginEdit;
  New := CopyOfPage(FPages[Index]);
  FOwned.Add(New);
  New.Name := Name;
  New.Renamed := True;
  FPages := Copy(FPages);
  FPages[Index] := New;
  FOwn := nil;
  EndEdit;
end;

end.
