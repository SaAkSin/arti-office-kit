{ Writes a document of Word as an OpenDocument text. A document that was read from one goes back
  into that file, and what was not changed stays there as it is, byte for byte. }
unit Office.Odt.Writer;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Office.Odt.Reader, Office.Word.Document;

{ Bridge may be nil. Then all of it is written anew. Losses gets the names of what the result does
  not have: "changes", "comments", "drawings", "equations", "columns". }
function WriteOdt(Document: TWordDocument; Bridge: TOdtBridge; NowUtc: TDateTime;
  Losses: TStrings): TBytes;

implementation

uses
  Contnrs, Math, StrUtils, Office.Drawio.Xml, Office.ZipArchive, Office.Word.Types,
  Office.Word.Styles, Office.Word.Numbering, Office.Word.Package, Office.Word.Content,
  Office.Word.Tables, Office.Odt.Files;

type
  TNodeStory = record
    Node: TXmlNode;
    Story: TWordStory;
    Para: Integer;
    Cell: TWordCell;
    Table: TWordTable;
    Row: TWordRow;
  end;

  { What the document was when it was opened, by the places of the elements }
  TSeen = class
    Data: TNodeStory;
  end;

  { A span or a link around letters }
  TLevel = record
    Node: TXmlNode;
    Tag, Name: string;
  end;
  TLevels = array of TLevel;

  TGridWidths = array of Integer;

  TBitKind = (bkText, bkThing, bkMark, bkPage);

  { A piece of a paragraph }
  TBit = record
    Kind: TBitKind;
    Chain: TLevels;
    { Letters, or XML }
    Text: string;
  end;

  TEntry = class
    Block: TWordBlock;
    Node: TXmlNode;
    { Own is where the block itself comes from, and Base where its looks come from. }
    Own, Base: TOdtOrigin;
    { The element of the flow that it belongs to, or nil }
    Place: TXmlNode;
    Xml: string;
    NumId: string;
    Level: Integer;
    IsMore: Boolean;
    Section: Integer;
    { The master page that it has to begin, as name#9number }
    Master: string;
    ChecksMaster: Boolean;
  end;

  TItem = record
    Xml: string;
    { Nil for what is only kept }
    Entry: TEntry;
  end;
  TItems = array of TItem;

  THeadKind = (hkDefault, hkEven, hkFirst);

  TSectionWork = record
    Origin: TOdtOrigin;
    Before: Integer;
    { The name of its master page }
    Master: string;
    { The columns are those of the page, and not of a part of the text. }
    OnPage: Boolean;
    Signature: string;
    Texts: array[Boolean, THeadKind] of string;
    HasText: array[Boolean, THeadKind] of Boolean;
  end;

  TOdtWriter = class
  private
    FDocument, FBefore: TWordDocument;
    FBridge: TOdtBridge;
    FSource: TOdtFile;
    FLosses: TStrings;
    FSeen: TStringList;
    { The texts that nodes come from, with the name of the part when it is one of the bridge }
    FTexts: TStringList;
    FReplace: TStringList;
    { Start tags in place of others }
    FTags: TStringList;
    FHeads: TStringList;
    FNames, FDerived, FCommon, FLists, FFaces, FMedia: TStringList;
    FNewStyles: array[TOdtPart] of string;
    FNewCommon, FNewMasters: string;
    FNewFaces: array[TOdtPart] of string;
    FPictures: array of TNamedBytes;
    FSections: TWordSections;
    FWorks: array of TSectionWork;
    FFirstMaster: string;
    FPart: TOdtPart;
    FStory: TWordStory;
    { Tags that can be there only once }
    FUsedTags: TList;
    { Of the paragraph }
    FBits: array of TBit;
    FBitCount: Integer;
    FPara: TWordParaResult;
    FParaIndex: Integer;
    FParaStyle: string;
    FParaBase: TOdtOrigin;
    { Fields that are open }
    FFields: array of record
      Instr: string;
      InResult, IsDone: Boolean;
      Link: string;
    end;
    FBookmarks: TStringList;
    procedure Lose(const What: string);
    function NewName(const Base: string): string;
    { Places }
    function PartOfSource(Source: TXmlSource): string;
    function FindOrigin(Source: TXmlSource; Start: Integer): TOdtOrigin;
    function OriginOf(Node: TXmlNode): TOdtOrigin;
    function BaseOf(Node: TXmlNode; const Props: string): TOdtOrigin;
    function SeenOf(const PartName: string; Start: Integer; const Kind: string): TSeen; overload;
    function SeenOf(Origin: TOdtOrigin; const Kind: string): TSeen; overload;
    procedure Learn(Story: TWordStory);
    procedure LearnAll;
    { Replacing parts of the file that was opened }
    procedure Put(Node: TXmlNode; const Text: string);
    function IsDirty(Node: TXmlNode): Boolean;
    function TagOf(Node: TXmlNode): string;
    function Written(Node: TXmlNode): string;
    procedure MarkUsed(Node: TXmlNode);
    procedure FixHeight(Node: TXmlNode; By: Integer);
    function OriginAt(const Data: TNodeStory): TOdtOrigin;
    { Styles }
    function FaceOf(const Family: string; Part: TOdtPart): string;
    procedure Change(Node: TXmlNode; const Changes: TOdtChanges);
    function Derive(const Family, Name, Base, Props: string; const Changes: TOdtChanges;
      const Letters: TOdtChanges = nil; const Tabs: string = '-'; Left: Integer = 0;
      const Master: string = '-'): string;
    function CommonName(const Id: string): string;
    function ListStyle(const NumId: string): string;
    function ParaKeysOf(Document: TWordDocument; Story: TWordStory; Index: Integer;
      out Borders: TOdtChanges; out FromList: Boolean): TOdtParaKeys;
    function MarkKeys(Before: TSeen; const Style: string): TOdtRunKeys;
    function RunKeysIn(Document: TWordDocument; Story: TWordStory; Index: Integer;
      RPr: TXmlNode; ForMark: Boolean = False): TOdtRunKeys;
    { Text }
    procedure AddBit(Kind: TBitKind; const Chain: TLevels; const Text: string);
    function Around(Run: TXmlNode; Origin: TOdtOrigin; const Link: string): TLevels;
    function LevelsOf(const Path: TXmlNodes): TLevels;
    procedure WalkPara(Node: TXmlNode; const Link: string);
    procedure WalkRun(Run: TXmlNode; const Link: string);
    function DrawingXml(Item: TXmlNode): string;
    function SizedXml(Origin: TOdtOrigin; Drawing: TXmlNode): string;
    function PictureName(const Id: string): string;
    function NoteXml(Item: TXmlNode): string;
    function Emit(First, Behind: Integer): string;
    procedure WritePara(Entry: TEntry);
    function WidthsOf(Table: TWordTable): TGridWidths;
    procedure WriteTable(Entry: TEntry);
    function MasterKey(Style: TOdtStyle; const Props: string): string;
    { Whether an element begins the page that it should. Wanted is what it has to say then. }
    function Fits(const Actual: string; var Wanted: string): Boolean;
    function FramePara(Node: TXmlNode; Entry: TEntry): string;
    function CellStyle(Cell: TWordCell; Base: TOdtOrigin): string;
    { Flow }
    function Linked(const Text: string): string;
    function ComposeStory(Story: TWordStory; Container: TXmlNode; Part: TOdtPart;
      Top: Boolean): string;
    function Compose(const Blocks: TWordBlocks; Container: TXmlNode; Top: Boolean): string;
    function Render(const Items: TItems; Top: Boolean): string;
    { Pages }
    procedure DropHalves;
    procedure WriteNotes;
    procedure PlanSections;
    function GeometryOf(const Section: TWordSection; OnPage: Boolean): string;
    function WantedMaster(Section: Integer; IsFirst: Boolean): string;
    function IsWrapped(Section: Integer): Boolean;
    function SectionStyle(const Section: TWordSection): string;
    function HeadText(Section: Integer; IsHead: Boolean; Kind: THeadKind;
      out Text: string): Boolean;
    function MasterFor(Section: Integer; Source: TXmlNode; InPlace: Boolean): string;
    procedure EditLayout(Layout: TXmlNode; Section: Integer; HasHead, HasFoot: Boolean);
    function Finished(Part: TOdtPart; const Body: string): string;
  public
    constructor Create(ADocument: TWordDocument; ABridge: TOdtBridge; ALosses: TStrings);
    destructor Destroy; override;
    function Write(NowUtc: TDateTime): TBytes;
  end;

const
  HeadKinds: array[THeadKind] of TWordHeaderKind = (whDefault, whEven, whFirst);
  CellProps = 'style:table-cell-properties';

{ Small things }

function AttributeIn(const Tag, Name: string): string;
var
  At, Behind: Integer;
begin
  Result := '';
  At := Pos(' ' + Name + '="', Tag);
  if At = 0 then Exit;
  Inc(At, Length(Name) + 3);
  Behind := Pos('"', Tag, At);
  Result := DecodeXmlText(Copy(Tag, At, Behind - At));
end;

function RawText(Node: TXmlNode): string;
var
  Item: TXmlNode;
begin
  Result := '';
  for Item in Node.Items do
    if Item.Kind = xnText then
      Result := Result + DecodeXmlText(Item.Raw);
end;

function RunText(Node: TXmlNode): string;
var
  Item: TXmlNode;
begin
  Result := '';
  for Item in Node.Items do
    if Item.Name = 'w:t' then
      Result := Result + RawText(Item)
    else if (Item.Kind = xnElement) and (Item.Name <> 'w:rPr') then
      Result := Result + #1;
end;

function TextOfMath(Node: TXmlNode): string;
var
  Item: TXmlNode;
begin
  Result := '';
  for Item in Node.Items do
    if Item.Name = 'm:t' then
      Result := Result + RawText(Item)
    else if Item.Kind = xnElement then
      Result := Result + TextOfMath(Item);
end;

function HasItem(Node: TXmlNode; const Name, Other: string): Boolean;
begin
  Result := (Node.Child(Name) <> nil) or (Node.Child(Other) <> nil);
end;

{ Whether a paragraph of Word has something inside, or looks of its own }
function HasAnything(Node: TXmlNode): Boolean;
var
  Item, Look: TXmlNode;
begin
  Result := False;
  if Node.Name <> 'w:p' then
    Exit(True);
  for Item in Node.Items do
    if Item.Name = 'w:pPr' then
    begin
      for Look in Item.Items do
        if Look.Name <> 'w:sectPr' then
          Exit(True);
    end
    else if (Item.Kind = xnElement) and (Pos('w:bookmark', Item.Name) <> 1) then
      Exit(True);
end;

function PageField(const Instr: string): string;
var
  Name: string;
begin
  Name := UpperCase(Trim(Instr)) + ' ';
  Name := Copy(Name, 1, Pos(' ', Name) - 1);
  Result := '';
  if Name = 'PAGE' then
    Result := '<text:page-number text:select-page="current">1</text:page-number>'
  else if Name = 'NUMPAGES' then
    Result := '<text:page-count>1</text:page-count>';
end;

function LinkField(const Instr: string): string;
var
  Rest: string;

  function Quoted: string;
  var
    At, Behind: Integer;
  begin
    Result := '';
    At := Pos('"', Rest);
    if At = 0 then Exit;
    Behind := Pos('"', Rest, At + 1);
    if Behind = 0 then Exit;
    Result := Copy(Rest, At + 1, Behind - At - 1);
    Delete(Rest, 1, Behind);
  end;

begin
  Result := '';
  Rest := Trim(Instr);
  if Pos('HYPERLINK', UpperCase(Rest)) <> 1 then Exit;
  if (Pos('\l', Rest) = 0) or (Pos('"', Rest) < Pos('\l', Rest)) then
    Result := Quoted;
  if Pos('\l', Rest) > 0 then
  begin
    Rest := Copy(Rest, Pos('\l', Rest) + 2, MaxInt);
    Result := Result + '#' + Quoted;
  end;
end;

{ A start tag with the number of its list, for Linked }
function Signed(const Tag, NumId: string; IsNew: Boolean): string;
begin
  Result := Copy(Tag, 1, Length(Tag) - 1) + #1 + IfThen(IsNew, 'n', 'k') + NumId + #1'>';
end;

function InList(const Path: TXmlNodes): Boolean;
var
  Node: TXmlNode;
begin
  Result := False;
  for Node in Path do
    Result := Result or (Node.Name = 'text:list');
end;

function IndexOfBlock(const Blocks: TWordBlocks; Block: TWordBlock): Integer;
begin
  for Result := 0 to High(Blocks) do
    if Blocks[Result] = Block then Exit;
  Result := -1;
end;

{ The frame below Top that a table is in }
function FrameOf(Top, Table: TXmlNode): TXmlNode;
var
  Item, Box: TXmlNode;
begin
  Result := nil;
  for Item in Top.Items do
    if Item.Name = 'draw:frame' then
    begin
      for Box in Item.Items do
        if (Box.Name = 'draw:text-box') and (IndexOfNode(Box.Items, Table) >= 0) then
          Exit(Item);
      Result := FrameOf(Item, Table);
      if Result <> nil then Exit;
    end
    else if (Item.Name = 'text:span') or (Item.Name = 'draw:text-box') then
    begin
      Result := FrameOf(Item, Table);
      if Result <> nil then Exit;
    end;
end;

function PointText(Value: Double): string;
begin
  Result := StringReplace(FormatFloat('0.##', Value), DefaultFormatSettings.DecimalSeparator,
    '.', []) + 'pt';
end;

{ A sign of the font Symbol or Wingdings as a letter that every font has }
function BulletOf(Level: TWordLevel): string;
var
  Code: Integer;
begin
  Result := Level.Text;
  if Result = '' then
    Exit(#$E2#$80#$A2);
  if (Length(Result) = 3) and (Result[1] = #$EF) then
  begin
    Code := (Ord(Result[1]) and 15) shl 12 or (Ord(Result[2]) and 63) shl 6 or
      Ord(Result[3]) and 63;
    case Code and $FF of
      $A7: Result := #$E2#$96#$AA;
      $6F, $A8: Result := #$E2#$97#$A6;
      $FC: Result := #$E2#$9C#$93;
      $D8: Result := #$E2#$9E#$A2;
      $2D: Result := '-';
    else
      Result := #$E2#$80#$A2;
    end;
  end;
end;

function Pristine(Node: TXmlNode): Boolean;
begin
  Result := (Node.Source <> nil) and
    (Node.Write = Copy(Node.Source.Text, Node.Start, Node.Finish - Node.Start));
end;

function InnerOf(Node: TXmlNode): string;
begin
  Result := '';
  if (Node <> nil) and not Node.SelfClosing then
    Result := Copy(Node.Source.Text, Node.StartTagEnd, Node.EndTagStart - Node.StartTagEnd);
end;

{ The start tag of an element with other values. An empty one leaves the attribute out. }
function TagWith(Node: TXmlNode; const Changes: array of string;
  const Name: string = ''): string;
var
  I, J: Integer;
  Value: string;
  Done: array of Boolean;
begin
  Done := nil;
  SetLength(Done, Length(Changes));
  Result := '<' + IfThen(Name = '', Node.Name, Name);
  for I := 0 to High(Node.Attributes) do
  begin
    Value := Node.Attributes[I].Value;
    J := 0;
    while J < High(Changes) do
    begin
      if Changes[J] = Node.Attributes[I].Name then
      begin
        Value := Changes[J + 1];
        Done[J] := True;
        if Value = '' then
          Value := #0;
      end;
      Inc(J, 2);
    end;
    if Value <> #0 then
      Result := Result + ' ' + Node.Attributes[I].Name + '="' + EscapeAttribute(Value) + '"';
  end;
  J := 0;
  while J < High(Changes) do
  begin
    if not Done[J] and (Changes[J + 1] <> '') then
      Result := Result + ' ' + Changes[J] + '="' + EscapeAttribute(Changes[J + 1]) + '"';
    Inc(J, 2);
  end;
  Result := Result + '>';
end;

function Closed(const Tag, Name, Inside: string): string;
begin
  if Inside = '' then
    Result := Copy(Tag, 1, Length(Tag) - 1) + '/>'
  else
    Result := Tag + Inside + '</' + Name + '>';
end;

{ Whether an element of the flow has a table in a frame }
procedure FramedTables(Node: TXmlNode; List: TList);
var
  Item: TXmlNode;
begin
  for Item in Node.Items do
    if (Node.Name = 'draw:text-box') and (Item.Name = 'table:table') then
      List.Add(Item)
    else if (Item.Name = 'draw:frame') or (Item.Name = 'draw:text-box') or
      (Item.Name = 'text:span') then
      FramedTables(Item, List);
end;

function IsLeaf(Node: TXmlNode): Boolean;
begin
  Result := (Node.Name = 'text:p') or (Node.Name = 'text:h') or (Node.Name = 'table:table');
end;

procedure FlowLeaves(Node: TXmlNode; List: TList);
var
  Item: TXmlNode;
begin
  for Item in Node.Items do
    if IsLeaf(Item) then
      List.Add(Item)
    else if (Item.Kind = xnElement) and IsOdtContainer(Item) then
      FlowLeaves(Item, List);
end;

constructor TOdtWriter.Create(ADocument: TWordDocument; ABridge: TOdtBridge; ALosses: TStrings);

  function NewList(Sorted: Boolean = False): TStringList;
  begin
    Result := TStringList.Create;
    Result.CaseSensitive := True;
    Result.UseLocale := False;
    Result.NameValueSeparator := #9;
    Result.Sorted := Sorted;
  end;

begin
  inherited Create;
  FDocument := ADocument;
  FBridge := ABridge;
  FLosses := ALosses;
  FSeen := NewList(True);
  FSeen.OwnsObjects := True;
  FSeen.Duplicates := dupAccept;
  FTexts := NewList;
  FReplace := NewList(True);
  FTags := NewList;
  FHeads := NewList;
  FNames := NewList(True);
  FNames.Duplicates := dupIgnore;
  FDerived := NewList;
  FCommon := NewList;
  FLists := NewList;
  FFaces := NewList;
  FMedia := NewList;
  FBookmarks := NewList;
  FUsedTags := TList.Create;
end;

destructor TOdtWriter.Destroy;
begin
  if FBridge = nil then
    FSource.Free
  else if FSource <> nil then
    FSource.ForgetStyles;
  FBefore.Free;
  FSeen.Free;
  FTexts.Free;
  FReplace.Free;
  FTags.Free;
  FHeads.Free;
  FNames.Free;
  FDerived.Free;
  FCommon.Free;
  FLists.Free;
  FFaces.Free;
  FMedia.Free;
  FBookmarks.Free;
  FUsedTags.Free;
  inherited Destroy;
end;

procedure TOdtWriter.Lose(const What: string);
begin
  if (FLosses <> nil) and (FLosses.IndexOf(What) < 0) then
    FLosses.Add(What);
end;

function TOdtWriter.NewName(const Base: string): string;
var
  I, At: Integer;
  Stem: string;
begin
  Stem := Base;
  { The copy of a copy counts on. }
  At := RPos('_io', Stem);
  if (At > 0) and (StrToIntDef(Copy(Stem, At + 3, 9), -1) >= 0) then
    Stem := Copy(Stem, 1, At - 1);
  I := 0;
  repeat
    Inc(I);
    Result := Stem + '_io' + IntToStr(I);
  until FNames.IndexOf(Result) < 0;
  FNames.Add(Result);
end;

{ Places }

function TOdtWriter.PartOfSource(Source: TXmlSource): string;
var
  I: Integer;
  Name: string;
  Root: TXmlNode;
begin
  Result := '';
  if (Source = nil) or (FBridge = nil) then Exit;
  I := FTexts.IndexOfObject(Source);
  if I >= 0 then
    Exit(FTexts[I]);
  for I := 0 to FBridge.Parts.Count - 1 do
  begin
    Name := TOdtOrigins(FBridge.Parts[I]).PartName;
    Root := FBefore.Package.Root(Name);
    if (Root <> nil) and (Root.Source.Text = Source.Text) then
      Result := Name;
  end;
  FTexts.AddObject(Result, Source);
end;

function TOdtWriter.FindOrigin(Source: TXmlSource; Start: Integer): TOdtOrigin;
var
  Name: string;
begin
  Result := nil;
  Name := PartOfSource(Source);
  if Name <> '' then
    Result := FBridge.OriginsOf(Name).Find(Start);
end;

function TOdtWriter.OriginOf(Node: TXmlNode): TOdtOrigin;
begin
  Result := nil;
  if (Node <> nil) and (Node.Source <> nil) then
    Result := FindOrigin(Node.Source, Node.Start);
end;

{ A paragraph or a run that is made from another one has a copy of its properties, which are
  right behind the start tag. }
function TOdtWriter.BaseOf(Node: TXmlNode; const Props: string): TOdtOrigin;
var
  Inner: TXmlNode;
begin
  Result := OriginOf(Node);
  if Result <> nil then Exit;
  Inner := Node.Child(Props);
  if (Inner <> nil) and (Inner.Source <> nil) then
    Result := FindOrigin(Inner.Source, Inner.Start - Length('<w:p>'));
end;

function SeenKey(const PartName: string; Start: Integer; const Kind: string): string;
begin
  Result := PartName + '#' + IntToHex(Start, 8) + Kind;
end;

function TOdtWriter.SeenOf(const PartName: string; Start: Integer; const Kind: string): TSeen;
var
  I: Integer;
begin
  Result := nil;
  if FSeen.Find(SeenKey(PartName, Start, Kind), I) then
    Result := TSeen(FSeen.Objects[I]);
end;

function TOdtWriter.SeenOf(Origin: TOdtOrigin; const Kind: string): TSeen;
begin
  Result := nil;
  if Origin <> nil then
    Result := SeenOf(Origin.Owner.PartName, Origin.Start, Kind);
end;

procedure TOdtWriter.Learn(Story: TWordStory);

  function Add(Node: TXmlNode; const Kind: string): TSeen;
  begin
    Result := TSeen.Create;
    Result.Data := Default(TNodeStory);
    Result.Data.Node := Node;
    Result.Data.Story := Story;
    FSeen.AddObject(SeenKey(Story.PartName, Node.Start, Kind), Result);
  end;

  procedure Runs(Node: TXmlNode; Para: Integer);
  var
    Item: TXmlNode;
  begin
    for Item in Node.Items do
      if Item.Name = 'w:r' then
        Add(Item, 'r').Data.Para := Para
      else if (Item.Name = 'w:hyperlink') or (Item.Name = 'w:fldSimple') then
        Runs(Item, Para);
  end;

  procedure Look(const Blocks: TWordBlocks);
  var
    Block: TWordBlock;
    Row: TWordRow;
    Cell: TWordCell;
  begin
    for Block in Blocks do
      if Block.Table <> nil then
      begin
        Add(Block.Table.Host.Node, 't').Data.Table := Block.Table;
        for Row in Block.Table.Rows do
        begin
          Add(Row.Host.Node, 'w').Data.Row := Row;
          for Cell in Row.Cells do
          begin
            Add(Cell.Host.Node, 'c').Data.Cell := Cell;
            Look(Cell.Blocks);
          end;
        end;
      end
      else
      begin
        Add(Story.Paras[Block.Para].Node, 'p').Data.Para := Block.Para;
        Runs(Story.Paras[Block.Para].Node, Block.Para);
      end;
  end;

begin
  if Story <> nil then
    Look(Story.Blocks);
end;

procedure TOdtWriter.LearnAll;
var
  I, J: Integer;
  Origins: TOdtOrigins;
  Origin: TOdtOrigin;
  Root: TXmlNode;
  IsFoot: Boolean;
begin
  for I := 0 to FBridge.Parts.Count - 1 do
  begin
    Origins := TOdtOrigins(FBridge.Parts[I]);
    { Two headers can have the same text. }
    Root := FDocument.Package.Root(Origins.PartName);
    if (Root <> nil) and (Root.Source <> nil) and
      (Root.Source.Text = FBefore.Package.Root(Origins.PartName).Source.Text) then
      FTexts.AddObject(Origins.PartName, Root.Source);
    for J := 0 to Origins.Count - 1 do
    begin
      Origin := Origins[J];
      Origin.Used := False;
      Origin.Alive := False;
      if Origin.Kind <> ooNote then Continue;
      IsFoot := Origin.Node.Attribute('text:note-class') <> 'endnote';
      if IsFoot then
        Learn(FBefore.NoteStory(wtFootnote, Origin.Text))
      else
        Learn(FBefore.NoteStory(wtEndnote, Origin.Text));
    end;
    if (Pos('word/header', Origins.PartName) = 1) then
      Learn(FBefore.PartStory(wtHeader, Origins.PartName))
    else if (Pos('word/footer', Origins.PartName) = 1) then
      Learn(FBefore.PartStory(wtFooter, Origins.PartName));
  end;
  Learn(FBefore.Body);
end;

{ Replacing }

function PlaceKey(Source: TXmlSource; Start: Integer): string;
begin
  Result := IntToHex(PtrUInt(Source), 16) + IntToHex(Start, 8);
end;

procedure TOdtWriter.Put(Node: TXmlNode; const Text: string);
var
  I: Integer;
  Key: string;
begin
  Key := PlaceKey(Node.Source, Node.Start);
  { The text is in the list as key#9text, and sorted by the key. }
  FReplace.Find(Key + #9, I);
  if (I < FReplace.Count) and (Copy(FReplace[I], 1, 24) = Key) then
    FReplace.Delete(I);
  FReplace.Add(Key + #9 + Text);
end;

function TOdtWriter.IsDirty(Node: TXmlNode): Boolean;
var
  I: Integer;
begin
  FReplace.Find(PlaceKey(Node.Source, Node.Start), I);
  Result := (I < FReplace.Count) and
    (Copy(FReplace[I], 1, 24) < PlaceKey(Node.Source, Node.Finish));
end;

{ An element of the file that was opened, with everything in it that has been replaced }
function TOdtWriter.Written(Node: TXmlNode): string;
var
  I: Integer;
  Key: string;
  Item: TXmlNode;
begin
  if Node.Kind <> xnElement then
    Exit(Node.Write);
  if not IsDirty(Node) then
    Exit(Node.Write);
  Key := PlaceKey(Node.Source, Node.Start);
  FReplace.Find(Key, I);
  if Copy(FReplace[I], 1, 24) = Key then
    Exit(Copy(FReplace[I], 26, MaxInt));
  Result := TagOf(Node);
  for Item in Node.Items do
    Result := Result + Written(Item);
  Result := Result + '</' + Node.Name + '>';
end;

function TOdtWriter.TagOf(Node: TXmlNode): string;
begin
  Result := FTags.Values[PlaceKey(Node.Source, Node.Start)];
  if Result = '' then
    Result := Copy(Node.Source.Text, Node.Start, Node.StartTagEnd - Node.Start);
  if Node.SelfClosing and (Result[Length(Result) - 1] = '/') then
    Delete(Result, Length(Result) - 1, 1);
end;

{ What is copied from an element that stays is not written a second time. }
procedure TOdtWriter.MarkUsed(Node: TXmlNode);
var
  Item: TXmlNode;
  Origin: TOdtOrigin;
begin
  for Item in Node.Items do
    if Item.Kind = xnElement then
    begin
      if Item.Name = 'w:bookmarkStart' then
      begin
        Origin := OriginOf(Item);
        if Origin <> nil then
          Origin.Used := True;
      end;
      MarkUsed(Item);
    end;
end;

procedure TOdtWriter.FixHeight(Node: TXmlNode; By: Integer);
var
  Name, Key, Tag: string;
begin
  if (Node.Name <> 'draw:frame') and (Node.Name <> 'draw:text-box') then Exit;
  Tag := TagWith(Node, []);
  for Name in ['fo:min-height', 'svg:height'] do
    if TwipsOf(Node.Attribute(Name)) > 0 then
      Tag := TagWith(Node, [Name, LengthText(Max(100, TwipsOf(Node.Attribute(Name)) + By))]);
  Key := PlaceKey(Node.Source, Node.Start);
  if FTags.IndexOfName(Key) < 0 then
    FTags.Add(Key + #9 + Tag);
end;

function TOdtWriter.OriginAt(const Data: TNodeStory): TOdtOrigin;
begin
  Result := FBridge.OriginsOf(Data.Story.PartName).Find(
    Data.Story.Paras[Data.Para].Node.Start);
end;

{ Styles }

function TOdtWriter.FaceOf(const Family: string; Part: TOdtPart): string;
var
  Key: string;
  I: Integer;
begin
  Key := IntToStr(Ord(Part)) + Family;
  Result := FFaces.Values[Key];
  if Result <> '' then Exit;
  Result := FSource.FaceNamed(Family, Part);
  if Result = '' then
  begin
    Result := Family;
    I := 1;
    { The name may stand for another font already. }
    while FSource.Face(Result, Part) <> Result do
    begin
      if FSource.Face(Result, Part) = '' then Break;
      Inc(I);
      Result := Family + IntToStr(I);
    end;
    FNewFaces[Part] := FNewFaces[Part] + '<style:font-face style:name="' +
      EscapeAttribute(Result) + '" svg:font-family="' + EscapeAttribute(QuoteFont(Family)) +
      '"/>';
  end;
  FFaces.Add(Key + #9 + Result);
end;

procedure TOdtWriter.Change(Node: TXmlNode; const Changes: TOdtChanges);
const
  Sides: array[0..3] of string = ('top', 'right', 'bottom', 'left');
var
  Item: TXmlAttribute;
  Side, Short, Value: string;
begin
  for Item in Changes do
  begin
    { One value for all sides gives way to four. }
    for Side in Sides do
      if (Item.Name = 'fo:border-' + Side) or (Item.Name = 'fo:padding-' + Side) or
        (Item.Name = 'fo:margin-' + Side) then
      begin
        Short := Copy(Item.Name, 1, Length(Item.Name) - Length(Side) - 1);
        if not Node.Has(Short) then Continue;
        Value := Node.Attribute(Short);
        Node.RemoveAttribute(Short);
        for Short in Sides do
          if not Node.Has(Copy(Item.Name, 1, Length(Item.Name) - Length(Side)) + Short) then
            Node.SetAttribute(Copy(Item.Name, 1, Length(Item.Name) - Length(Side)) + Short,
              Value);
        Break;
      end;
    if Item.Value = '' then
      Node.RemoveAttribute(Item.Name)
    else if Pos('style:font-name', Item.Name) = 1 then
      Node.SetAttribute(Item.Name, FaceOf(Item.Value, FPart))
    else
      Node.SetAttribute(Item.Name, Item.Value);
  end;
end;

{ An automatic style like another one, with some changes. Props is the element that they are made
  in, and Letters are for the style:text-properties of a paragraph. "-" for Tabs and Master leaves
  them as they are. }
function TOdtWriter.Derive(const Family, Name, Base, Props: string; const Changes: TOdtChanges;
  const Letters: TOdtChanges; const Tabs: string; Left: Integer; const Master: string): string;
var
  Key: string;
  Item: TXmlAttribute;
  Style: TOdtStyle;
  Node, Inner: TXmlNode;
  I: Integer;

  function Part(const Name: string; Behind: Boolean): TXmlNode;
  var
    Old: TXmlNode;
  begin
    Old := Node.Child(Name);
    if Old <> nil then
    begin
      Result := FSource.Pool.Copy(Old);
      Node.Items[Node.IndexOf(Old)] := Result;
    end
    else
    begin
      Result := FSource.Pool.NewElement(Name, []);
      if Behind then
        AddNode(Node.Items, Result)
      else
        InsertNode(Node.Items, 0, Result);
    end;
    Node.ItemsChanged := True;
  end;

begin
  if (Length(Changes) = 0) and (Length(Letters) = 0) and (Tabs = '-') and (Master = '-') then
    Exit(Name);
  Key := IntToStr(Ord(FPart)) + #1 + Family + #1 + Name + #1 + Tabs + #1 + IntToStr(Left) + #1 +
    Master;
  for Item in Changes do
    Key := Key + #1 + Item.Name + '=' + Item.Value;
  Key := Key + #1 + '-';
  for Item in Letters do
    Key := Key + #1 + Item.Name + '=' + Item.Value;
  Key := StringReplace(Key, #9, #2, [rfReplaceAll]);
  Result := FDerived.Values[Key];
  if Result <> '' then Exit;
  Style := nil;
  if Name <> '' then
    Style := FSource.Find(Family, Name, FPart);
  if (Style <> nil) and Style.IsAuto then
  begin
    Result := NewName(Name);
    Node := FSource.Pool.Copy(Style.Node);
    Node.SetAttribute('style:name', Result);
  end
  else
  begin
    Result := NewName(Base);
    Node := FSource.Pool.NewElement('style:style', ['style:name', Result, 'style:family',
      Family]);
    if Name <> '' then
      Node.SetAttribute('style:parent-style-name', Name);
  end;
  Inner := nil;
  if (Length(Changes) > 0) or (Tabs <> '-') or (Master <> '-') then
  begin
    Inner := Part(Props, False);
    Change(Inner, Changes);
  end;
  if Tabs <> '-' then
  begin
    for I := High(Inner.Items) downto 0 do
      if Inner.Items[I].Name = 'style:tab-stops' then
        RemoveNodes(Inner.Items, I, 1);
    InsertNode(Inner.Items, 0, FSource.Pool.NewRaw('<style:tab-stops>' +
      TabStopsXml(Tabs, Left) + '</style:tab-stops>', xnMarkup));
    Inner.ItemsChanged := True;
  end;
  if Master <> '-' then
  begin
    I := StrToIntDef(Copy(Master, Pos(#9, Master) + 1, 20), -1);
    if I >= 0 then
      Inner.SetAttribute('style:page-number', IntToStr(I))
    else if Inner.Has('style:page-number') then
      Inner.RemoveAttribute('style:page-number');
    Key := Copy(Master, 1, Pos(#9, Master) - 1);
    Node.RemoveAttribute('style:master-page-name');
    { An empty name takes back that of a parent. }
    if (Key <> '') or (Node.Has('style:parent-style-name') and
      (MasterOf(FSource, FSource.FindCommon(Family,
      Node.Attribute('style:parent-style-name'))) <> '')) then
      Node.SetAttribute('style:master-page-name', Key);
    Key := StringReplace(IntToStr(Ord(FPart)) + #1 + Family + #1 + Name + #1 + Tabs + #1 +
      IntToStr(Left) + #1 + Master, #9, #2, [rfReplaceAll]);
    for Item in Changes do
      Key := Key + #1 + Item.Name + '=' + Item.Value;
    Key := Key + #1 + '-';
    for Item in Letters do
      Key := Key + #1 + Item.Name + '=' + Item.Value;
  end;
  if Length(Letters) > 0 then
    Change(Part(TextProps, True), Letters);
  FDerived.Add(Key + #9 + Result);
  FNewStyles[FPart] := FNewStyles[FPart] + Node.Write;
  FSource.AddStyle(Node.Write, FPart, True);
end;

function EncodedName(const Name: string): string;
var
  I: Integer;
begin
  Result := '';
  for I := 1 to Length(Name) do
    if (Name[I] in ['0'..'9', 'A'..'Z', 'a'..'z', '.', '-']) or (Name[I] >= #128) then
      Result := Result + Name[I]
    else
      Result := Result + '_' + LowerCase(IntToHex(Ord(Name[I]), 2)) + '_';
end;

{ The common style for one of Word, which is made when there is none }
function TOdtWriter.CommonName(const Id: string): string;
var
  Style: TWordStyle;
  Parent, Shown, Id2: string;
  Props: TOdtProps;
  Look: TWordParaResult;
  Before, After: TOdtParaKeys;
  Node, Inner, PPr: TXmlNode;
  Changes: TOdtChanges;
  Part: TOdtPart;
begin
  Style := FDocument.Styles.Find(Id);
  if (Style = nil) or (Style.Kind <> wsParagraph) then
    Style := FDocument.Styles.DefaultStyle(wsParagraph);
  if Style = nil then
    Id2 := 'Normal'
  else
    Id2 := Style.Id;
  if (FBridge <> nil) and (FBridge.Styles.IndexOfName(Id2) >= 0) then
    Exit(FBridge.Styles.Values[Id2]);
  if FCommon.IndexOfName(Id2) >= 0 then
    Exit(FCommon.Values[Id2]);
  if (FBridge <> nil) and ((Style = nil) or Style.IsDefault) then
    Exit('');
  { A style that is based on itself ends here. }
  FCommon.Add(Id2 + #9);
  Shown := 'Standard';
  Parent := '';
  if (Style <> nil) and not Style.IsDefault then
  begin
    Shown := Style.Name;
    if Pos('heading ', LowerCase(Shown)) = 1 then
      Shown := 'H' + Copy(Shown, 2, MaxInt);
    if Style.BasedOn <> '' then
      Parent := CommonName(Style.BasedOn);
  end;
  Result := EncodedName(Shown);
  if FSource.FindCommon('paragraph', Result) <> nil then
    Result := NewName(Result);
  PPr := FDocument.Pool.NewElement('w:pPr', []);
  AddNode(PPr.Items, FDocument.Pool.NewElement('w:pStyle', ['w:val', Id2]));
  Look := FDocument.Styles.ResolvePara(PPr, Default(TWordTablePlace), Default(TWordParaLook));
  Part := FPart;
  FPart := opStyles;
  Props := TOdtProps.Create;
  try
    Node := FSource.Pool.NewElement('style:style', ['style:name', Result, 'style:family',
      'paragraph']);
    if Result <> Shown then
      Node.SetAttribute('style:display-name', Shown);
    if Parent <> '' then
      Node.SetAttribute('style:parent-style-name', Parent);
    Node.SetAttribute('style:class', 'text');
    if (Style <> nil) and InRange(Style.HeadingLevel, 1, 9) then
      Node.SetAttribute('style:default-outline-level', IntToStr(Style.HeadingLevel));
    FSource.Collect(FSource.FindCommon('paragraph', Parent), ParaProps, Props);
    Before := OdtParaKeys(Props);
    After := WordParaKeys(Look.Look, Look.SpaceBefore, Look.SpaceAfter);
    Changes := ParaChanges(Before, After);
    if (Parent = '') and (wpWidow in Look.Look.IsOn) then
    begin
      AddChange(Changes, 'fo:orphans', '2');
      AddChange(Changes, 'fo:widows', '2');
    end;
    Inner := FSource.Pool.NewElement(ParaProps, []);
    Change(Inner, Changes);
    AddNode(Node.Items, Inner);
    Props.Free;
    Props := TOdtProps.Create;
    FSource.Collect(FSource.FindCommon('paragraph', Parent), TextProps, Props);
    Inner := FSource.Pool.NewElement(TextProps, []);
    Change(Inner, RunChanges(OdtRunKeys(Props, FSource, opStyles), WordRunKeys(
      FDocument.Styles.ResolveRun(nil, Look, Default(TWordTablePlace)).Look)));
    AddNode(Node.Items, Inner);
  finally
    Props.Free;
    FPart := Part;
  end;
  FNames.Add(Result);
  FCommon.Values[Id2] := Result;
  FNewCommon := FNewCommon + Node.Write;
  FSource.AddStyle(Node.Write, opStyles, False);
end;

function TOdtWriter.ListStyle(const NumId: string): string;
var
  Key, Text, Format, Letters: string;
  List: TWordList;
  Level: TWordLevel;
  I, J, Shown: Integer;
  Prefix, Suffix: string;
  Changes: TOdtChanges;
  Node: TXmlNode;
begin
  if (FBridge <> nil) and (FBridge.Lists.IndexOfName(NumId) >= 0) then
    Exit(FBridge.Lists.Values[NumId]);
  Key := IntToStr(Ord(FPart)) + ':' + NumId;
  Result := FLists.Values[Key];
  if Result <> '' then Exit;
  Result := NewName('L');
  FLists.Add(Key + #9 + Result);
  Text := '<text:list-style style:name="' + Result + '">';
  List := FDocument.Numbering.Find(NumId);
  if List <> nil then
    for I := 0 to 8 do
    begin
      Level := List.Levels[I];
      if Level = nil then Continue;
      Changes := nil;
      if wrBold in Level.Run.Given then
        AddChange(Changes, 'fo:font-weight', IfThen(wrBold in Level.Run.IsOn, 'bold', 'normal'));
      if (wrColor in Level.Run.Given) and (ColorOf('#' + Level.Run.Color) <> '') then
        AddChange(Changes, 'fo:color', '#' + LowerCase(Level.Run.Color));
      if Level.IsBullet then
      begin
        Letters := BulletOf(Level);
        Text := Text + '<text:list-level-style-bullet text:level="' + IntToStr(I + 1) +
          '" text:bullet-char="' + EscapeAttribute(Letters) + '">';
        Format := 'text:list-level-style-bullet';
      end
      else
      begin
        Shown := 0;
        Prefix := Level.Text;
        Suffix := '';
        for J := 0 to I do
          if Pos('%' + IntToStr(J + 1), Level.Text) > 0 then
          begin
            if Shown = 0 then
              Prefix := Copy(Level.Text, 1, Pos('%' + IntToStr(J + 1), Level.Text) - 1);
            Inc(Shown);
            Suffix := Copy(Level.Text, Pos('%' + IntToStr(J + 1), Level.Text) + 2, MaxInt);
          end;
        Format := OdtNumberFormat(Level.Format);
        if Shown = 0 then
          Format := '';
        Text := Text + '<text:list-level-style-number text:level="' + IntToStr(I + 1) +
          '" style:num-prefix="' + EscapeAttribute(Prefix) + '" style:num-suffix="' +
          EscapeAttribute(Suffix) + '" style:num-format="' + EscapeAttribute(Format) + '"' +
          IfThen(Shown > 1, ' text:display-levels="' + IntToStr(Shown) + '"') +
          IfThen(Max(Level.Start, List.StartOver[I]) <> 1, ' text:start-value="' +
          IntToStr(Max(Level.Start, List.StartOver[I])) + '"') + '>';
        Format := 'text:list-level-style-number';
      end;
      Text := Text + '<style:list-level-properties ' +
        'text:list-level-position-and-space-mode="label-alignment">' +
        '<style:list-level-label-alignment text:label-followed-by="' +
        IfThen(Level.Suffix = wxTab, 'listtab', IfThen(Level.Suffix = wxSpace, 'space',
        'nothing')) + '" fo:text-indent="' + LengthText(Level.Para.First) +
        '" fo:margin-left="' + LengthText(Level.Para.Left) + '"/></style:list-level-properties>';
      if Length(Changes) > 0 then
      begin
        Node := FSource.Pool.NewElement(TextProps, []);
        Change(Node, Changes);
        Text := Text + Node.Write;
      end;
      Text := Text + '</' + Format + '>';
    end;
  FNewStyles[FPart] := FNewStyles[FPart] + Text + '</text:list-style>';
end;

function BorderText(const Border: TWordBorder): string;
var
  Kind: string;
begin
  if not Border.IsDrawn then
    Exit('none');
  Kind := 'solid';
  if Border.Style = 'double' then
    Kind := 'double'
  else if Pos('dot', LowerCase(Border.Style)) = 1 then
    Kind := 'dotted'
  else if Pos('dash', LowerCase(Border.Style)) = 1 then
    Kind := 'dashed';
  Result := PointText(Max(0.25, Border.Width * IfThen(Kind = 'double', 3, 1))) + ' ' + Kind +
    ' #' + IfThen(Border.Color = '', '000000', LowerCase(Border.Color));
end;

{ The keys of a paragraph without the indents that come from its list }
function TOdtWriter.ParaKeysOf(Document: TWordDocument; Story: TWordStory; Index: Integer;
  out Borders: TOdtChanges; out FromList: Boolean): TOdtParaKeys;
const
  Names: array[wsTop..wsRight] of string = ('top', 'left', 'bottom', 'right');
var
  Look: TWordParaResult;
  Level: TWordLevel;
  Side: TWordSide;
begin
  Look := Document.ParaLook(Story, Index);
  Result := WordParaKeys(Look.Look, Look.SpaceBefore, Look.SpaceAfter);
  FromList := False;
  if Look.NumId <> '' then
  begin
    Level := Document.Numbering.LevelOf(Look.NumId, Look.NumLevel);
    if (Level <> nil) and (Level.Para.Left = Result.Left) and
      (Level.Para.First = Result.First) then
    begin
      FromList := True;
      Result.Left := 0;
      Result.First := 0;
    end;
  end;
  Borders := nil;
  for Side := wsTop to wsRight do
    AddChange(Borders, 'fo:border-' + Names[Side], BorderText(Look.Look.Borders[Side]));
end;

function TOdtWriter.RunKeysIn(Document: TWordDocument; Story: TWordStory; Index: Integer;
  RPr: TXmlNode; ForMark: Boolean): TOdtRunKeys;
var
  Para: TWordParaResult;
begin
  if (Document = FDocument) and (Story = FStory) and (Index = FParaIndex) then
    Para := FPara
  else
    Para := Document.ParaLook(Story, Index);
  Result := WordRunKeys(Document.Styles.ResolveRun(RPr, Para,
    Document.TablePlace(Story.CellOf(Index)), ForMark).Look);
end;

{ The inside of a paragraph }

procedure TOdtWriter.AddBit(Kind: TBitKind; const Chain: TLevels; const Text: string);
begin
  if FBitCount = Length(FBits) then
    SetLength(FBits, FBitCount * 2 + 16);
  FBits[FBitCount].Kind := Kind;
  FBits[FBitCount].Chain := Chain;
  FBits[FBitCount].Text := Text;
  Inc(FBitCount);
end;

function TOdtWriter.LevelsOf(const Path: TXmlNodes): TLevels;
var
  I: Integer;
begin
  Result := nil;
  SetLength(Result, Length(Path));
  for I := 0 to High(Path) do
  begin
    Result[I].Node := Path[I];
    Result[I].Name := Path[I].Name;
    Result[I].Tag := TagWith(Path[I], []);
  end;
end;

{ The spans and links around the letters of a run }
function TOdtWriter.Around(Run: TXmlNode; Origin: TOdtOrigin; const Link: string): TLevels;
var
  Before: TSeen;
  Now: TOdtRunKeys;
  Changes: TOdtChanges;
  I, J, Inner: Integer;
  Name: string;
  HasLink: Boolean;
  Props: TOdtProps;
  Style: TOdtStyle;

  procedure Without(Index: Integer);
  var
    K: Integer;
  begin
    for K := Index to High(Result) - 1 do
      Result[K] := Result[K + 1];
    SetLength(Result, Length(Result) - 1);
  end;

begin
  Result := nil;
  Before := nil;
  if Origin <> nil then
  begin
    Result := LevelsOf(Origin.Path);
    Before := SeenOf(Origin, 'r');
  end
  else
    { New letters look like those before them. }
    for I := FBitCount - 1 downto 0 do
      if (FBits[I].Kind = bkText) and (Length(FBits[I].Chain) > 0) then
      begin
        Result := Copy(FBits[I].Chain);
        Break;
      end;
  { Only a link that is still there }
  HasLink := False;
  for I := High(Result) downto 0 do
    if Result[I].Name = 'text:a' then
      if (Link <> '') and (Result[I].Node <> nil) and
        (Result[I].Node.Attribute('xlink:href') = Link) then
        HasLink := True
      else
        Without(I);
  Now := RunKeysIn(FDocument, FStory, FParaIndex, Run.Child('w:rPr'));
  if (Before <> nil) and (FParaBase <> nil) and (FParaStyle <> '') and
    (OriginAt(Before.Data).Node.Attribute('text:style-name') = FParaStyle) then
    Changes := RunChanges(RunKeysIn(FBefore, Before.Data.Story, Before.Data.Para,
      Before.Data.Node.Child('w:rPr')), Now)
  else
  begin
    Props := TOdtProps.Create;
    try
      FSource.Collect(FSource.Find('paragraph', FParaStyle, FPart), TextProps, Props);
      for I := 0 to High(Result) do
      begin
        Name := AttributeIn(Result[I].Tag, 'text:style-name');
        if Name = '' then Continue;
        Style := FSource.Find('text', Name, FPart);
        if Style <> nil then
          FSource.Collect(Style, TextProps, Props, True, False);
      end;
      Changes := RunChanges(OdtRunKeys(Props, FSource, FPart), Now);
    finally
      Props.Free;
    end;
  end;
  if Length(Changes) > 0 then
  begin
    Inner := -1;
    for I := 0 to High(Result) do
      if (Result[I].Name = 'text:span') and
        (AttributeIn(Result[I].Tag, 'text:style-name') <> '') then
        Inner := I;
    if Inner >= 0 then
    begin
      Name := Derive('text', AttributeIn(Result[Inner].Tag, 'text:style-name'), 'T', TextProps,
        Changes);
      Result[Inner].Tag := '<text:span text:style-name="' + EscapeAttribute(Name) + '">';
      Result[Inner].Node := nil;
    end
    else
    begin
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)].Name := 'text:span';
      Result[High(Result)].Node := nil;
      Result[High(Result)].Tag := '<text:span text:style-name="' + EscapeAttribute(Derive('text',
        '', 'T', TextProps, Changes)) + '">';
    end;
  end;
  if (Link <> '') and not HasLink then
  begin
    SetLength(Result, Length(Result) + 1);
    for J := High(Result) downto 1 do
      Result[J] := Result[J - 1];
    Result[0].Node := nil;
    Result[0].Name := 'text:a';
    Result[0].Tag := '<text:a xlink:type="simple" xlink:href="' + EscapeAttribute(Link) + '">';
  end;
end;

procedure TOdtWriter.WalkPara(Node: TXmlNode; const Link: string);
var
  Item, Inner: TXmlNode;
  Origin: TOdtOrigin;
  Name, Target: string;
  Relation: TWordRelation;
  Chain: TLevels;
begin
  for Item in Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    Name := Item.Name;
    if Name = 'w:r' then
      WalkRun(Item, Link)
    else if Name = 'w:hyperlink' then
    begin
      Target := '';
      if Item.Has('r:id') and FDocument.Package.Relation(FStory.PartName,
        Item.Attribute('r:id'), Relation) then
        Target := Relation.Target;
      if Item.Has('w:anchor') then
        Target := Target + '#' + Item.Attribute('w:anchor');
      WalkPara(Item, Target);
    end
    else if Name = 'w:fldSimple' then
    begin
      Origin := OriginOf(Item);
      Inner := Item.Child('w:r');
      if (Origin <> nil) and (Origin.Kind = ooField) then
        AddBit(bkThing, LevelsOf(Origin.Path), Origin.Node.Write)
      else if PageField(Item.Attribute('w:instr')) <> '' then
      begin
        Chain := nil;
        if Inner <> nil then
          Chain := Around(Inner, nil, Link);
        AddBit(bkThing, Chain, PageField(Item.Attribute('w:instr')));
      end
      else
        WalkPara(Item, Link);
    end
    else if Name = 'w:bookmarkStart' then
    begin
      Origin := OriginOf(Item);
      if (Origin <> nil) and (Origin.Kind = ooKeep) then
      begin
        if not Origin.Used then
          AddBit(bkMark, LevelsOf(Origin.Path), Written(Origin.Node));
        Origin.Used := True;
      end
      else if (Copy(Item.Attribute('w:name'), 1, 4) <> '_odt') and
        (Item.Attribute('w:name') <> '_GoBack') and (FBookmarks.IndexOfName(
        Item.Attribute('w:id')) < 0) then
      begin
        FBookmarks.Add(Item.Attribute('w:id') + #9 + Item.Attribute('w:name'));
        AddBit(bkMark, nil, '<text:bookmark-start text:name="' +
          EscapeAttribute(Item.Attribute('w:name')) + '"/>');
      end;
    end
    else if Name = 'w:bookmarkEnd' then
    begin
      Target := FBookmarks.Values[Item.Attribute('w:id')];
      if Target <> '' then
      begin
        FBookmarks.Values[Item.Attribute('w:id')] := '';
        AddBit(bkMark, nil, '<text:bookmark-end text:name="' + EscapeAttribute(Target) + '"/>');
      end;
    end
    else if (Name = 'w:del') or (Name = 'w:moveFrom') then
      Lose('changes')
    else if (Name = 'm:oMath') or (Name = 'm:oMathPara') then
    begin
      Lose('equations');
      AddBit(bkText, nil, TextOfMath(Item));
    end
    else if (Name = 'w:ins') or (Name = 'w:moveTo') then
    begin
      Lose('changes');
      WalkPara(Item, Link);
    end
    else if (Name = 'w:smartTag') or (Name = 'w:customXml') or (Name = 'w:dir') or
      (Name = 'w:bdo') or (Name = 'w:sdt') or (Name = 'w:sdtContent') then
      WalkPara(Item, Link)
    else if Pos('w:comment', Name) = 1 then
      Lose('comments');
  end;
end;

procedure TOdtWriter.WalkRun(Run: TXmlNode; const Link: string);
var
  Origin: TOdtOrigin;
  Item: TXmlNode;
  Chain: TLevels;
  HasChain: Boolean;
  Name, Text, Where: string;
  I: Integer;

  procedure Letters(const Text: string);
  begin
    if Text = '' then Exit;
    if not HasChain then
      Chain := Around(Run, Origin, Where);
    HasChain := True;
    AddBit(bkText, Chain, Text);
  end;

  procedure Thing(const Text: string);
  begin
    if Text = '' then Exit;
    if not HasChain then
      Chain := Around(Run, Origin, Where);
    HasChain := True;
    AddBit(bkThing, Chain, Text);
  end;

  { Only what fields show is written. }
  function IsHidden: Boolean;
  var
    I: Integer;
  begin
    Result := False;
    for I := 0 to High(FFields) do
      if not FFields[I].InResult or FFields[I].IsDone then
        Exit(True);
  end;

begin
  Origin := OriginOf(Run);
  if Origin <> nil then
  begin
    if (Origin.Kind = ooField) and (RunText(Run) = Origin.Text) then
    begin
      AddBit(bkThing, LevelsOf(Origin.Path), Origin.Node.Write);
      Exit;
    end;
    if (Origin.Kind = ooNote) and HasItem(Run, 'w:footnoteReference', 'w:endnoteReference') then
    begin
      AddBit(bkThing, LevelsOf(Origin.Path), Written(Origin.Node));
      Exit;
    end;
    if (Origin.Kind = ooDrawing) and (Run.Child('w:drawing') <> nil) then
    begin
      AddBit(bkThing, LevelsOf(Origin.Path), SizedXml(Origin, Run.Child('w:drawing')));
      Exit;
    end;
  end
  else
    Origin := BaseOf(Run, 'w:rPr');
  if (Origin <> nil) and not (Origin.Kind in [ooRun, ooField]) then
    Origin := nil;
  HasChain := False;
  Chain := nil;
  Where := Link;
  for I := 0 to High(FFields) do
    if FFields[I].Link <> '' then
      Where := FFields[I].Link;
  for Item in Run.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    Name := Item.Name;
    if Name = 'w:fldChar' then
    begin
      Text := Item.Attribute('w:fldCharType');
      if Text = 'begin' then
      begin
        SetLength(FFields, Length(FFields) + 1);
        FFields[High(FFields)].Instr := '';
        FFields[High(FFields)].InResult := False;
        FFields[High(FFields)].IsDone := False;
        FFields[High(FFields)].Link := '';
      end
      else if Length(FFields) > 0 then
        if Text = 'separate' then
          with FFields[High(FFields)] do
          begin
            InResult := True;
            Link := LinkField(Instr);
            if Link <> '' then
              Where := Link;
            HasChain := False;
          end
        else if Text = 'end' then
        begin
          Text := PageField(FFields[High(FFields)].Instr);
          I := Length(FFields) - 1;
          if (Text <> '') and not FFields[I].IsDone then
          begin
            SetLength(FFields, I);
            if not IsHidden then
              Thing(Text);
          end
          else
            SetLength(FFields, I);
          Where := Link;
          HasChain := False;
        end;
    end
    else if Name = 'w:instrText' then
    begin
      if (Length(FFields) > 0) and not FFields[High(FFields)].InResult then
        FFields[High(FFields)].Instr := FFields[High(FFields)].Instr + RawText(Item);
    end
    else if IsHidden then
      Continue
    else if (Length(FFields) > 0) and (PageField(FFields[High(FFields)].Instr) <> '') then
    begin
      Text := PageField(FFields[High(FFields)].Instr);
      if Name = 'w:rPr' then Continue;
      FFields[High(FFields)].IsDone := True;
      Thing(Text);
    end
    else if Name = 'w:t' then
      Letters(ItemText(Item))
    else if (Name = 'w:tab') or (Name = 'w:ptab') then
      Letters(#9)
    else if Name = 'w:noBreakHyphen' then
      Letters(#$E2#$80#$91)
    else if Name = 'w:softHyphen' then
      Letters(#$C2#$AD)
    else if Name = 'w:cr' then
      Letters(#10)
    else if Name = 'w:sym' then
      Letters(CodePointToUtf8(StrToIntDef('$' + Item.Attribute('w:char'), $2022)))
    else if Name = 'w:br' then
    begin
      if Item.Attribute('w:type') = 'page' then
        AddBit(bkPage, nil, '')
      else if Item.Attribute('w:type') <> 'column' then
        Letters(#10);
    end
    else if (Name = 'w:footnoteReference') or (Name = 'w:endnoteReference') then
      Thing(NoteXml(Item))
    else if (Name = 'w:drawing') or (Name = 'w:pict') or (Name = 'w:object') or
      (Name = 'mc:AlternateContent') then
      Thing(DrawingXml(Item))
    else if Name = 'w:commentReference' then
      Lose('comments');
  end;
end;

{ Letters for a paragraph. AfterSpace says whether a space right before is there already, and at
  the start of a paragraph spaces do not count. }
function TextXml(const Text: string; var AfterSpace: Boolean; AtEnd: Boolean): string;
var
  I, Count: Integer;
begin
  Result := '';
  I := 1;
  while I <= Length(Text) do
  begin
    case Text[I] of
      ' ':
        begin
          Count := 1;
          while (I + Count <= Length(Text)) and (Text[I + Count] = ' ') do
            Inc(Count);
          Inc(I, Count);
          if not AfterSpace and not (AtEnd and (I > Length(Text)) and (Count = 1)) then
          begin
            Result := Result + ' ';
            Dec(Count);
          end;
          if Count = 1 then
            Result := Result + '<text:s/>'
          else if Count > 1 then
            Result := Result + '<text:s text:c="' + IntToStr(Count) + '"/>';
          AfterSpace := Count = 0;
          Continue;
        end;
      #9: Result := Result + '<text:tab/>';
      #10: Result := Result + '<text:line-break/>';
      '&': Result := Result + '&amp;';
      '<': Result := Result + '&lt;';
      '>': Result := Result + '&gt;';
      #0..#8, #11..#31: ;
    else
      Result := Result + Text[I];
    end;
    AfterSpace := False;
    Inc(I);
  end;
end;

function TOdtWriter.Emit(First, Behind: Integer): string;
var
  Open: TLevels;
  I, J, Same, Last: Integer;
  AfterSpace: Boolean;

  procedure CloseTo(Count: Integer);
  var
    K: Integer;
  begin
    for K := High(Open) downto Count do
      Result := Result + '</' + Open[K].Name + '>';
    SetLength(Open, Count);
  end;

begin
  Result := '';
  Open := nil;
  AfterSpace := True;
  Last := Behind - 1;
  while (Last >= First) and (FBits[Last].Kind = bkMark) do
    Dec(Last);
  for I := First to Behind - 1 do
  begin
    if FBits[I].Text = '' then Continue;
    Same := 0;
    while (Same < Length(Open)) and (Same < Length(FBits[I].Chain)) and
      (Open[Same].Tag = FBits[I].Chain[Same].Tag) and
      (Open[Same].Node = FBits[I].Chain[Same].Node) do
      Inc(Same);
    CloseTo(Same);
    for J := Same to High(FBits[I].Chain) do
    begin
      SetLength(Open, J + 1);
      Open[J] := FBits[I].Chain[J];
      Result := Result + Open[J].Tag;
    end;
    if FBits[I].Kind = bkText then
      Result := Result + TextXml(FBits[I].Text, AfterSpace, I = Last)
    else
    begin
      Result := Result + FBits[I].Text;
      if FBits[I].Kind = bkThing then
        AfterSpace := False;
    end;
  end;
  CloseTo(0);
end;

procedure TOdtWriter.WritePara(Entry: TEntry);
var
  Before, Seen: TSeen;
  PPr, Tag: TXmlNode;
  Style, Name, Actual, Wanted, Tabs, Element, Start: string;
  Old, New: TOdtParaKeys;
  OldBorders, NewBorders, Changes, Letters: TOdtChanges;
  Props: TOdtProps;
  First, I, Level, TabLeft: Integer;
  Found: TOdtStyle;
  IsSame, IsOwn, Breaks, HasBreak, FromList, WasFromList: Boolean;

  function StyleOf(Node: TXmlNode): string;
  begin
    Result := '';
    if (Node <> nil) and (Node.Child('w:pPr') <> nil) and
      (Node.Child('w:pPr').Child('w:pStyle') <> nil) then
      Result := Node.Child('w:pPr').Child('w:pStyle').Attribute('w:val');
  end;

  function BreakBehind(Style: TOdtStyle): Boolean;
  var
    Props: TOdtProps;
  begin
    Props := TOdtProps.Create;
    try
      FSource.Collect(Style, ParaProps, Props);
      Result := Props['fo:break-after'] = 'page';
    finally
      Props.Free;
    end;
  end;

  { The indent of a paragraph whose own one is taken away }
  function OwnLeft(const Name: string): Integer;
  var
    Style: TOdtStyle;
    Props: TOdtProps;
  begin
    Style := FSource.Find('paragraph', Name, FPart);
    if (Style <> nil) and Style.IsAuto then
      Style := FSource.FindCommon('paragraph', Style.Parent);
    Props := TOdtProps.Create;
    try
      FSource.Collect(Style, ParaProps, Props);
      Result := OdtParaKeys(Props).Left;
    finally
      Props.Free;
    end;
  end;

  function FullTag(const Style: string; Again: Boolean): string;
  begin
    if Tag = nil then
      Result := '<' + Element + IfThen(Style <> '', ' text:style-name="' +
        EscapeAttribute(Style) + '"') + IfThen(Element = 'text:h', ' text:outline-level="' +
        IntToStr(Level) + '"') + '>'
    else if Again then
      Result := TagWith(Tag, ['text:style-name', Style, 'text:outline-level',
        IfThen(Element = 'text:h', IntToStr(Level)), 'xml:id', '', 'text:id', ''], Element)
    else
      Result := TagWith(Tag, ['text:style-name', Style, 'text:outline-level',
        IfThen(Element = 'text:h', IntToStr(Level))], Element);
  end;

begin
  FParaIndex := Entry.Block.Para;
  FPara := FDocument.ParaLook(FStory, FParaIndex);
  Before := SeenOf(Entry.Base, 'p');
  IsOwn := Entry.Own <> nil;
  if Before = nil then
    Entry.Base := nil;
  { The page that it begins }
  Wanted := '-';
  Found := nil;
  if Entry.Base <> nil then
    Found := FSource.Find('paragraph', Entry.Base.Node.Attribute('text:style-name'),
      Entry.Base.Part);
  Actual := MasterKey(Found, ParaProps);
  if Entry.ChecksMaster then
  begin
    Name := Entry.Master;
    if not Fits(Actual, Name) then
      Wanted := Name;
  end
  else if not IsOwn and (Actual <> #9'-1') then
    Wanted := #9'-1';
  if IsOwn and (Wanted = '-') and Pristine(Entry.Node) then
  begin
    MarkUsed(Entry.Node);
    Entry.Xml := Written(Entry.Own.Node);
    Exit;
  end;
  PPr := Entry.Node.Child('w:pPr');
  IsSame := (Entry.Base <> nil) and SameText(StyleOf(Before.Data.Node), StyleOf(Entry.Node)) and
    (Entry.Base.Part = FPart);
  Props := TOdtProps.Create;
  try
    WasFromList := False;
    New := ParaKeysOf(FDocument, FStory, FParaIndex, NewBorders, FromList);
    if IsSame then
    begin
      Style := Entry.Base.Node.Attribute('text:style-name');
      Old := ParaKeysOf(FBefore, Before.Data.Story, Before.Data.Para, OldBorders, WasFromList);
    end
    else
    begin
      Style := CommonName(StyleOf(Entry.Node));
      FSource.Collect(FSource.FindCommon('paragraph', Style), ParaProps, Props);
      Old := OdtParaKeys(Props);
      Actual := MasterKey(FSource.FindCommon('paragraph', Style), ParaProps);
      Name := Entry.Master;
      Wanted := '-';
      if not Fits(Actual, Name) then
        Wanted := Name;
      OldBorders := nil;
      for I := 0 to High(NewBorders) do
        AddChange(OldBorders, NewBorders[I].Name, 'none');
    end;
    Changes := ParaChanges(Old, New);
    if FromList and (not WasFromList or IsSame and (Entry.Base.NumId <> Entry.NumId)) then
    begin
      { An indent of the paragraph itself would win over that of the list. }
      AddChange(Changes, 'fo:margin-left', '');
      AddChange(Changes, 'fo:text-indent', '');
    end;
    if not FromList and (WasFromList or (FPara.NumId <> '') and (not IsSame or
      (Entry.Base.NumId <> Entry.NumId))) then
    begin
      AddChange(Changes, 'fo:margin-left', LengthText(New.Left));
      AddChange(Changes, 'fo:text-indent', LengthText(New.First));
    end;
    TabLeft := New.Left;
    if FromList then
      TabLeft := OwnLeft(Style);
    for I := 0 to High(NewBorders) do
      if NewBorders[I].Value <> OldBorders[I].Value then
        AddChange(Changes, NewBorders[I].Name, NewBorders[I].Value);
    Tabs := '-';
    { They are counted from the left end of the text. }
    if (Old.Tabs <> New.Tabs) or (Old.Left <> New.Left) and (New.Tabs <> '') then
      Tabs := New.Tabs;
    FParaStyle := Style;
    FParaBase := nil;
    if IsSame then
      FParaBase := Entry.Base;
    FBitCount := 0;
    WalkPara(Entry.Node, '');
    { A break at the end belongs to the paragraph. }
    HasBreak := False;
    Breaks := IsSame and BreakBehind(FSource.Find('paragraph', Style, FPart));
    for I := FBitCount - 1 downto 0 do
      if FBits[I].Kind = bkPage then
      begin
        HasBreak := True;
        FBits[I].Kind := bkMark;
        Break;
      end
      else if FBits[I].Kind <> bkMark then
        Break;
    if Breaks <> HasBreak then
      AddChange(Changes, 'fo:break-after', IfThen(HasBreak, 'page', 'auto'));
    Letters := nil;
    I := 0;
    while (I < FBitCount) and (FBits[I].Kind = bkMark) do
      Inc(I);
    if I = FBitCount then
    begin
      Seen := nil;
      if IsSame then
        Seen := Before;
      { The height of an empty line comes from the end of the paragraph. }
      if PPr <> nil then
        Letters := RunChanges(MarkKeys(Seen, Style), RunKeysIn(FDocument, FStory,
          FParaIndex, PPr.Child('w:rPr'), True))
      else
        Letters := RunChanges(MarkKeys(Seen, Style), RunKeysIn(FDocument, FStory,
          FParaIndex, nil, True));
    end;
    Tag := nil;
    if IsOwn or IsSame then
      Tag := Entry.Base.Node;
    Level := FDocument.Styles.HeadingOf(PPr);
    Element := 'text:p';
    if (Tag <> nil) and IsSame and (Level = FBefore.Styles.HeadingOf(
      Before.Data.Node.Child('w:pPr'))) then
    begin
      Element := Tag.Name;
      Level := StrToIntDef(Tag.Attribute('text:outline-level'), Max(1, Level));
    end
    else if Level > 0 then
      Element := 'text:h';
    Name := Derive('paragraph', Style, 'P', ParaProps, Changes, Letters, Tabs,
      TabLeft, Wanted);
    First := 0;
    for I := 0 to FBitCount do
      if (I = FBitCount) or (FBits[I].Kind = bkPage) then
      begin
        Start := FullTag(Name, not IsOwn or (First > 0));
        Entry.Xml := Entry.Xml + Closed(Start, Element, Emit(First, I));
        First := I + 1;
        if I < FBitCount then
        begin
          { What comes behind the break begins a page. }
          Changes := nil;
          AddChange(Changes, 'fo:break-before', 'page');
          Wanted := '-';
          if MasterKey(FSource.Find('paragraph', Name, FPart), ParaProps) <> #9'-1' then
            Wanted := #9'-1';
          Name := Derive('paragraph', Name, 'P', ParaProps, Changes, nil, '-', 0, Wanted);
        end;
      end;
  finally
    Props.Free;
  end;
end;

{ Tables }

function CellLook(Document: TWordDocument; Cell: TWordCell): TOdtChanges;
const
  Names: array[wsTop..wsRight] of string = ('top', 'left', 'bottom', 'right');
var
  Side: TWordSide;
  Margins: TWordMargins;
  Fill, Align: string;
begin
  Result := nil;
  for Side := wsTop to wsRight do
    AddChange(Result, 'fo:border-' + Names[Side], BorderText(CellBorderOf(
      Document.Styles.Theme, Cell.Table, Cell, Side)));
  Margins := CellMarginsOf(Cell.Table, Cell);
  AddChange(Result, 'fo:padding-top', LengthText(Max(0, Margins.Top)));
  AddChange(Result, 'fo:padding-left', LengthText(Max(0, Margins.Left)));
  AddChange(Result, 'fo:padding-bottom', LengthText(Max(0, Margins.Bottom)));
  AddChange(Result, 'fo:padding-right', LengthText(Max(0, Margins.Right)));
  Fill := CellFillOf(Document.Styles.Theme, Cell.Table, Cell);
  AddChange(Result, 'fo:background-color', IfThen(Fill = '', 'transparent',
    '#' + LowerCase(Fill)));
  Align := '';
  if (Cell.Properties <> nil) and (Cell.Properties.Child('w:vAlign') <> nil) then
    Align := Cell.Properties.Child('w:vAlign').Attribute('w:val');
  if Align = 'center' then
    Align := 'middle'
  else if Align <> 'bottom' then
    Align := 'top';
  AddChange(Result, 'style:vertical-align', Align);
end;

function Differing(const Old, New: TOdtChanges): TOdtChanges;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to High(New) do
    if (I > High(Old)) or (Old[I].Value <> New[I].Value) then
      AddChange(Result, New[I].Name, New[I].Value);
end;

function TOdtWriter.CellStyle(Cell: TWordCell; Base: TOdtOrigin): string;
var
  Before: TSeen;
  Old: TOdtChanges;
begin
  Result := '';
  Old := nil;
  Before := SeenOf(Base, 'c');
  if (Before <> nil) and (Base.Part = FPart) then
  begin
    Result := Base.Node.Attribute('table:style-name');
    Old := CellLook(FBefore, Before.Data.Cell);
  end;
  Result := Derive('table-cell', Result, 'Cell', CellProps,
    Differing(Old, CellLook(FDocument, Cell)));
end;

function RowLook(Row: TWordRow): TOdtChanges;
var
  Height: TXmlNode;
  Exact, Least, Whole: string;
begin
  Exact := '';
  Least := '';
  Whole := 'auto';
  if Row.Properties <> nil then
  begin
    Height := Row.Properties.Child('w:trHeight');
    if Height <> nil then
      if Height.Attribute('w:hRule') = 'exact' then
        Exact := LengthText(StrToIntDef(Height.Attribute('w:val'), 0))
      else if StrToIntDef(Height.Attribute('w:val'), 0) > 0 then
        Least := LengthText(StrToIntDef(Height.Attribute('w:val'), 0));
    if (Row.Properties.Child('w:cantSplit') <> nil) and
      IsOnText(Row.Properties.Child('w:cantSplit').Attribute('w:val', '1')) then
      Whole := 'always';
  end;
  Result := nil;
  AddChange(Result, 'style:row-height', Exact);
  AddChange(Result, 'style:min-row-height', Least);
  AddChange(Result, 'fo:keep-together', Whole);
end;

function TableLook(Table: TWordTable; const Widths: TGridWidths): TOdtChanges;
var
  Width, Total, Left: Integer;
  Align: string;
  Item: TXmlNode;
begin
  Total := 0;
  for Width in Widths do
    Inc(Total, Width);
  Align := 'left';
  Left := 0;
  if Table.Properties <> nil then
  begin
    Item := Table.Properties.Child('w:jc');
    if Item <> nil then
    begin
      Align := Item.Attribute('w:val');
      if Align = 'end' then
        Align := 'right'
      else if (Align <> 'center') and (Align <> 'right') then
        Align := 'left';
    end;
    Item := Table.Properties.Child('w:tblInd');
    if (Item <> nil) and (Align = 'left') then
      Left := StrToIntDef(Item.Attribute('w:w'), 0);
  end;
  Result := nil;
  AddChange(Result, 'style:width', LengthText(Total));
  AddChange(Result, 'table:align', Align);
  AddChange(Result, 'style:writing-mode', IfThen((Table.Properties <> nil) and
    (Table.Properties.Child('w:bidiVisual') <> nil) and
    IsOnText(Table.Properties.Child('w:bidiVisual').Attribute('w:val', '1')), 'rl-tb', ''));
  AddChange(Result, 'fo:margin-left', LengthText(Left));
end;

{ The widths of the columns in twips. A file of Word may say them in the grid, in the cells or for
  the whole table, or not at all. This goes the same way as the pages on the screen, except that
  columns nobody gave a width share the room evenly. }
function TOdtWriter.WidthsOf(Table: TWordTable): TGridWidths;
var
  Wanted: TGridWidths;
  I, Count, Total, WantedTotal, Given, Room, Missing: Integer;
  HasAll, Even, IsFixed: Boolean;
  Row: TWordRow;
  Cell: TWordCell;
  Section: TWordSection;

  function Said(Node: TXmlNode; const Name: string; Whole: Integer): Integer;
  var
    Text: string;
  begin
    Result := 0;
    Node := ChildOf(Node, Name);
    if Node = nil then Exit;
    Text := Node.Attribute('w:w');
    if Pos('%', Text) > 0 then
      Result := Round(WholeOf(Text, 0) / 100 * Whole)
    else if Node.Attribute('w:type') = 'pct' then
      Result := Round(WholeOf(Text, 0) / 5000 * Whole)
    else if Node.Attribute('w:type', 'dxa') = 'dxa' then
      Result := WholeOf(Text, 0);
  end;

begin
  Count := Table.ColCount;
  Result := nil;
  SetLength(Result, Count);
  Total := 0;
  Even := True;
  for I := 0 to Min(Count, Length(Table.Grid)) - 1 do
  begin
    Result[I] := Table.Grid[I];
    Inc(Total, Result[I]);
    Even := Even and (Abs(Result[I] - Result[0]) < 20);
  end;
  if Table.Outer <> nil then
  begin
    Wanted := WidthsOf(Table.Outer.Table);
    Room := 0;
    for I := Table.Outer.Col to Min(Table.Outer.Col + Table.Outer.Span, Length(Wanted)) - 1 do
      Inc(Room, Wanted[I]);
    Room := Max(300, Room - 216);
  end
  else
  begin
    I := 0;
    if FStory = FDocument.Body then
      I := FDocument.SectionOf(Table.Rows[0].Cells[0].FirstPara);
    Section := FDocument.Sections[I];
    Room := Max(300, Section.Width - Section.Left - Section.Right);
    if Length(Section.Columns) > 1 then
      Room := Section.Columns[0];
  end;
  IsFixed := (ChildOf(Table.Properties, 'w:tblLayout') <> nil) and
    (Table.Properties.Child('w:tblLayout').Attribute('w:type') = 'fixed');
  Given := Said(Table.Properties, 'w:tblW', Room);
  Wanted := nil;
  SetLength(Wanted, Count);
  for Row in Table.Rows do
    for Cell in Row.Cells do
      if Cell.Span = 1 then
        Wanted[Cell.Col] := Max(Wanted[Cell.Col], Said(Cell.Properties, 'w:tcW',
          IfThen(Given > 0, Given, Room)));
  HasAll := Count > 0;
  WantedTotal := 0;
  for I := 0 to Count - 1 do
  begin
    HasAll := HasAll and (Wanted[I] > 0);
    Inc(WantedTotal, Wanted[I]);
  end;
  if HasAll and not IsFixed and (Even or (Total <= 0)) and
    (Abs(WantedTotal - Total) > Count * 20) then
  begin
    Result := Wanted;
    Total := WantedTotal;
  end;
  Missing := 0;
  for I := 0 to Count - 1 do
    Inc(Missing, Ord(Result[I] <= 0));
  if Missing > 0 then
  begin
    WantedTotal := Max(300, (IfThen(Given > 0, Given, Room) - Total) div Missing);
    for I := 0 to Count - 1 do
      if Result[I] <= 0 then
      begin
        Result[I] := WantedTotal;
        Inc(Total, WantedTotal);
      end;
  end;
  if IsFixed then Exit;
  WantedTotal := Total;
  if Given > 0 then
    WantedTotal := Given
  else if Total > Room + 240 then
    WantedTotal := Room;
  if Abs(WantedTotal - Total) > 20 then
    for I := 0 to Count - 1 do
      Result[I] := Round(Result[I] / Total * WantedTotal);
end;

procedure TOdtWriter.WriteTable(Entry: TEntry);
var
  Table: TWordTable;
  Before: TSeen;
  Base, Origin: TOdtOrigin;
  Item: TXmlNode;
  Text, Name, Wanted, Actual, Inside, Tag: string;
  R, C, I, At, Height: Integer;
  Cell: TWordCell;
  Row: TWordRow;
  IsHeader, SameGrid: Boolean;
  Changes, Old: TOdtChanges;
  Container: TXmlNode;
  Found: TOdtStyle;
  Widths: TGridWidths;

  function HeightOf(Table: TWordTable): Integer;
  var
    Row: TWordRow;
  begin
    Result := 0;
    for Row in Table.Rows do
      if (Row.Properties <> nil) and (Row.Properties.Child('w:trHeight') <> nil) then
        Inc(Result, StrToIntDef(Row.Properties.Child('w:trHeight').Attribute('w:val'), 0));
  end;

begin
  Table := Entry.Block.Table;
  Base := Entry.Base;
  Before := SeenOf(Base, 't');
  if Before = nil then
    Base := nil;
  Wanted := '-';
  Found := nil;
  Widths := WidthsOf(Table);
  if Base <> nil then
    Found := FSource.Find('table', Base.Node.Attribute('table:style-name'), Base.Part);
  Actual := MasterKey(Found, 'style:table-properties');
  { A table in a frame leaves the page to the paragraph around it. }
  if Entry.ChecksMaster and ((Entry.Own = nil) or (Entry.Place = Entry.Own.Node)) then
  begin
    Name := Entry.Master;
    if not Fits(Actual, Name) then
      Wanted := Name;
  end
  else if (Entry.Own = nil) and (Actual <> #9'-1') then
    Wanted := #9'-1';
  if (Entry.Own <> nil) and (Wanted = '-') and Pristine(Entry.Node) then
  begin
    MarkUsed(Entry.Node);
    Entry.Xml := Written(Entry.Own.Node);
    Exit;
  end;
  Name := '';
  Old := nil;
  SameGrid := False;
  if Base <> nil then
  begin
    if Base.Part = FPart then
      Name := Base.Node.Attribute('table:style-name');
    Old := TableLook(Before.Data.Table, TGridWidths(Before.Data.Table.Grid));
    SameGrid := (Entry.Own <> nil) and (Length(Widths) = Length(Before.Data.Table.Grid));
    if SameGrid then
      for I := 0 to High(Widths) do
        SameGrid := SameGrid and (Widths[I] = Before.Data.Table.Grid[I]);
  end;
  Name := Derive('table', Name, 'Table', 'style:table-properties',
    Differing(Old, TableLook(Table, Widths)), nil, '-', 0, Wanted);
  if Entry.Own <> nil then
    Text := TagWith(Base.Node, ['table:style-name', Name])
  else
    Text := '<table:table table:name="' + NewName('Table') + '" table:style-name="' +
      EscapeAttribute(Name) + '">';
  if Entry.Own <> nil then
    for Item in Base.Node.Items do
      if (Item.Name = 'table:title') or (Item.Name = 'table:desc') or
        (Pos('office:', Item.Name) = 1) then
        Text := Text + Written(Item);
  if SameGrid then
  begin
    for Item in Base.Node.Items do
      if (Pos('table:table-column', Item.Name) = 1) or
        (Item.Name = 'table:table-header-columns') then
        Text := Text + Item.Write;
  end
  else
    for I := 0 to High(Widths) do
    begin
      Changes := nil;
      AddChange(Changes, 'style:column-width', LengthText(Widths[I]));
      Text := Text + '<table:table-column table:style-name="' + EscapeAttribute(Derive(
        'table-column', '', 'Column', 'style:table-column-properties', Changes)) + '"/>';
    end;
  IsHeader := False;
  for R := 0 to High(Table.Rows) do
  begin
    Row := Table.Rows[R];
    if (R = 0) and Row.IsHeader then
    begin
      IsHeader := True;
      Text := Text + '<table:table-header-rows>';
    end
    else if IsHeader and not Row.IsHeader then
    begin
      IsHeader := False;
      Text := Text + '</table:table-header-rows>';
    end;
    Origin := BaseOf(Row.Host.Node, 'w:trPr');
    if (Origin <> nil) and ((Origin.Kind <> ooRow) or (Origin.Part <> FPart)) then
      Origin := nil;
    Name := '';
    Old := nil;
    Before := SeenOf(Origin, 'w');
    if Before <> nil then
    begin
      Name := Origin.Node.Attribute('table:style-name');
      Old := RowLook(Before.Data.Row);
    end;
    Name := Derive('table-row', Name, 'Row', 'style:table-row-properties',
      Differing(Old, RowLook(Row)));
    if (Origin <> nil) and not Origin.Used then
      Tag := TagWith(Origin.Node, ['table:style-name', Name,
        'table:number-rows-repeated', ''])
    else
      Tag := '<table:table-row table:style-name="' + EscapeAttribute(Name) + '">';
    if Origin <> nil then
      Origin.Used := True;
    Text := Text + Tag;
    At := 0;
    for C := 0 to High(Row.Cells) do
    begin
      Cell := Row.Cells[C];
      while At < Cell.Col do
      begin
        Text := Text + '<table:table-cell office:value-type="string"><text:p/></table:table-cell>';
        Inc(At);
      end;
      Inc(At, Cell.Span);
      if Cell.RowSpan = 0 then
      begin
        for I := 1 to Cell.Span do
          Text := Text + '<table:covered-table-cell/>';
        Continue;
      end;
      Origin := BaseOf(Cell.Host.Node, 'w:tcPr');
      if (Origin <> nil) and ((Origin.Kind <> ooCell) or (Origin.Part <> FPart) or
        (Origin.Node.Name <> 'table:table-cell')) then
        Origin := nil;
      Name := CellStyle(Cell, Origin);
      Container := nil;
      if (Origin <> nil) and not Origin.Used then
      begin
        Container := Origin.Node;
        Tag := TagWith(Container, ['table:style-name', Name, 'table:number-columns-repeated', '',
          'table:number-columns-spanned', IfThen(Cell.Span > 1, IntToStr(Cell.Span)),
          'table:number-rows-spanned', IfThen(Cell.RowSpan > 1, IntToStr(Cell.RowSpan))]);
        Origin.Used := True;
      end
      else
        Tag := '<table:table-cell table:style-name="' + EscapeAttribute(Name) + '"' +
          IfThen(Cell.Span > 1, ' table:number-columns-spanned="' + IntToStr(Cell.Span) + '"') +
          IfThen(Cell.RowSpan > 1, ' table:number-rows-spanned="' + IntToStr(Cell.RowSpan) +
          '"') + ' office:value-type="string">';
      Inside := Compose(Cell.Blocks, Container, False);
      if Inside = '' then
        Inside := '<text:p/>';
      Text := Text + Tag + Inside + '</table:table-cell>';
      for I := 2 to Cell.Span do
        Text := Text + '<table:covered-table-cell/>';
    end;
    while At < Table.ColCount do
    begin
      Text := Text + '<table:table-cell office:value-type="string"><text:p/></table:table-cell>';
      Inc(At);
    end;
    Text := Text + '</table:table-row>';
  end;
  if IsHeader then
    Text := Text + '</table:table-header-rows>';
  Entry.Xml := Text + '</table:table>';
  { A frame that is as high as its table grows and shrinks with it. }
  if (Entry.Own <> nil) and (Entry.Place <> Entry.Own.Node) then
  begin
    Height := HeightOf(Table) - HeightOf(SeenOf(Base, 't').Data.Table);
    if Height <> 0 then
      for I := 0 to High(Entry.Own.Path) - 1 do
        FixHeight(Entry.Own.Path[I], Height);
  end;
end;

{ The flow of paragraphs and tables }

function TOdtWriter.Compose(const Blocks: TWordBlocks; Container: TXmlNode;
  Top: Boolean): string;
var
  Entries: TObjectList;
  Leaves, Frames: TList;
  Items: TItems;
  HasPlaced: Boolean;

  procedure Take(Node: TXmlNode);
  var
    I: Integer;
    Entry: TEntry;
  begin
    for I := 0 to Entries.Count - 1 do
    begin
      Entry := TEntry(Entries[I]);
      if (Entry.Place <> Node) or (Entry.Xml = '') then Continue;
      SetLength(Items, Length(Items) + 1);
      Items[High(Items)].Xml := Entry.Xml;
      Items[High(Items)].Entry := Entry;
    end;
  end;

  procedure Keep(const Xml: string);
  begin
    if Xml = '' then Exit;
    SetLength(Items, Length(Items) + 1);
    Items[High(Items)].Xml := Xml;
    Items[High(Items)].Entry := nil;
  end;

  { The entries of a place, when each of them is what it was in its list }
  function IsIntact(List: TXmlNode): Boolean;
  var
    Own: TList;
    I, J, Count: Integer;
    Entry: TEntry;
  begin
    Result := False;
    Own := TList.Create;
    try
      FlowLeaves(List, Own);
      for J := 0 to Own.Count - 1 do
      begin
        Count := 0;
        for I := 0 to Entries.Count - 1 do
        begin
          Entry := TEntry(Entries[I]);
          if Entry.Place <> TXmlNode(Own[J]) then Continue;
          Inc(Count);
          if Entry.Own = nil then Exit;
          if Entry.Own.Kind <> ooPara then Continue;
          if (Entry.Own.NumId <> Entry.NumId) or (Entry.Own.Level <> Entry.Level) or
            (Entry.Own.IsMore <> Entry.IsMore) then Exit;
        end;
        if Count = 0 then Exit;
      end;
      Result := True;
    finally
      Own.Free;
    end;
  end;

  function Rebuilt(Node: TXmlNode): string;
  var
    Item: TXmlNode;
    Before: TItems;
    I: Integer;
  begin
    Result := '';
    for Item in Node.Items do
      if IsLeaf(Item) then
      begin
        Before := Items;
        Items := nil;
        Take(Item);
        for I := 0 to High(Items) do
          Result := Result + Items[I].Xml;
        Items := Before;
      end
      else if (Item.Kind = xnElement) and IsOdtContainer(Item) then
        Result := Result + Rebuilt(Item)
      else
        Result := Result + Written(Item);
    if Node.SelfClosing then
      Result := Node.Write
    else
      Result := TagOf(Node) + Result + '</' + Node.Name + '>';
  end;

  procedure Walk(Node: TXmlNode);
  var
    Item: TXmlNode;
    Own: TList;
    Before: TItems;
    I: Integer;
    Text: string;
  begin
    for Item in Node.Items do
      if IsLeaf(Item) then
      begin
        if not HasPlaced then
          Take(nil);
        HasPlaced := True;
        Take(Item);
      end
      else if (Item.Kind <> xnElement) or not IsOdtContainer(Item) then
        Keep(Written(Item))
      else if Item.Name = 'text:list' then
      begin
        Own := TList.Create;
        try
          FlowLeaves(Item, Own);
          if (Own.Count > 0) and not HasPlaced then
          begin
            Take(nil);
            HasPlaced := True;
          end;
          if IsIntact(Item) then
          begin
            Text := Rebuilt(Item);
            for I := 0 to Entries.Count - 1 do
              if (Own.Count > 0) and (TEntry(Entries[I]).Place = TXmlNode(Own[0])) and
                (TEntry(Entries[I]).NumId <> '') then
              begin
                Text := Signed(TagOf(Item), TEntry(Entries[I]).NumId, False) +
                  Copy(Text, Length(TagOf(Item)) + 1, MaxInt);
                Break;
              end;
            Keep(Text);
          end
          else
            for I := 0 to Own.Count - 1 do
              Take(TXmlNode(Own[I]));
        finally
          Own.Free;
        end;
      end
      else
      begin
        Own := TList.Create;
        Before := Items;
        Items := nil;
        try
          FlowLeaves(Item, Own);
          Walk(Item);
          Text := Render(Items, False);
        finally
          Items := Before;
        end;
        { A section without text goes away with it. }
        if (Own.Count = 0) or (Text <> '') then
          Keep(Closed(TagOf(Item), Item.Name, Text));
        Own.Free;
      end;
  end;

var
  Block: TWordBlock;
  Entry, Last: TEntry;
  I, J, Index, LastIndex, Section: Integer;
  Look: TWordParaResult;
  Node: TXmlNode;
  Alive: Boolean;
begin
  Entries := TObjectList.Create(True);
  Leaves := TList.Create;
  Frames := TList.Create;
  Items := nil;
  try
    if Container <> nil then
      FlowLeaves(Container, Leaves);
    Last := nil;
    LastIndex := -1;
    Section := -1;
    for Block in Blocks do
    begin
      if Block.Table <> nil then
        Node := Block.Table.Host.Node
      else
        Node := FStory.Paras[Block.Para].Node;
      Entry := TEntry.Create;
      Entries.Add(Entry);
      Entry.Block := Block;
      Entry.Node := Node;
      Entry.Own := OriginOf(Node);
      Entry.Section := 0;
      if Top then
        Entry.Section := FDocument.SectionOf(Block.Para);
      if (Entry.Own <> nil) and (Entry.Own.Kind = ooEmpty) then
      begin
        { Only Word needs it, behind a table and at the end of something. }
        if not HasAnything(Node) and ((Block = Blocks[0]) or
          (Blocks[IndexOfBlock(Blocks, Block) - 1].Table <> nil)) and
          ((Block = Blocks[High(Blocks)]) or (ChildOf(Node.Child('w:pPr'), 'w:sectPr') <> nil)) then
        begin
          Entries.Delete(Entries.Count - 1);
          Continue;
        end;
        Entry.Own := nil;
      end
      else
      begin
        Entry.Base := Entry.Own;
        if Entry.Base = nil then
          Entry.Base := BaseOf(Node, IfThen(Block.Table <> nil, 'w:tblPr', 'w:pPr'));
        if (Entry.Base <> nil) and
          ((Entry.Base.Kind = ooTable) <> (Block.Table <> nil)) then
          Entry.Base := nil;
        if (Entry.Base <> nil) and not (Entry.Base.Kind in [ooPara, ooTable]) then
          Entry.Base := nil;
        if Entry.Base = nil then
          Entry.Own := nil;
      end;
      if Entry.Own <> nil then
      begin
        Index := -1;
        for Node in Entry.Own.Path do
          if (Index < 0) and IsLeaf(Node) then
          begin
            Index := Leaves.IndexOf(Node);
            Entry.Place := Node;
          end;
        if (Index < LastIndex) or (Index < 0) or Entry.Own.Used then
          Entry.Own := nil
        else
        begin
          LastIndex := Index;
          Entry.Own.Used := True;
        end;
      end;
      if Entry.Own = nil then
      begin
        Entry.Place := nil;
        if Last <> nil then
          Entry.Place := Last.Place;
      end;
      if Top and (Entry.Section <> Section) then
      begin
        Entry.Master := WantedMaster(Entry.Section, Section < 0);
        Section := Entry.Section;
      end
      else
        Entry.Master := #9'-1';
      Entry.ChecksMaster := Top;
      if Block.Table = nil then
      begin
        Look := FDocument.ParaLook(FStory, Block.Para);
        Entry.NumId := Look.NumId;
        Entry.Level := Look.NumLevel;
        if (Look.NumId = '') and (Entry.Base <> nil) and Entry.Base.IsMore then
        begin
          Entry.NumId := Entry.Base.NumId;
          Entry.Level := Entry.Base.Level;
          Entry.IsMore := True;
        end;
      end
      else if Last <> nil then
      begin
        { A table goes with the item before it. }
        if (Entry.Own <> nil) and (Length(Entry.Own.Path) > 1) and
          InList(Entry.Own.Path) then
        begin
          Entry.NumId := Last.NumId;
          Entry.Level := Last.Level;
          Entry.IsMore := Last.NumId <> '';
        end;
      end;
      Last := Entry;
    end;
    { The paragraph around a frame begins the page, and not the table in it. }
    for I := 0 to Entries.Count - 1 do
    begin
      Entry := TEntry(Entries[I]);
      if (Entry.Block.Table = nil) or (Entry.Own = nil) or (Entry.Own.Node = Entry.Place) then
        Continue;
      for J := I + 1 to Entries.Count - 1 do
        if (TEntry(Entries[J]).Own <> nil) and (TEntry(Entries[J]).Own.Node = Entry.Place) and
          (TEntry(Entries[J]).Master = #9'-1') then
          TEntry(Entries[J]).Master := Entry.Master;
    end;
    { The tables come first, because paragraphs may hold them in frames. }
    for I := 0 to Entries.Count - 1 do
    begin
      Entry := TEntry(Entries[I]);
      if Entry.Block.Table = nil then Continue;
      WriteTable(Entry);
      if (Entry.Own <> nil) and (Entry.Place <> Entry.Own.Node) then
      begin
        if Entry.Xml <> Entry.Own.Node.Write then
          Put(Entry.Own.Node, Entry.Xml);
        Entry.Xml := '';
      end;
    end;
    for I := 0 to Leaves.Count - 1 do
    begin
      Frames.Clear;
      if TXmlNode(Leaves[I]).Name <> 'table:table' then
        FramedTables(TXmlNode(Leaves[I]), Frames);
      if Frames.Count = 0 then Continue;
      Last := nil;
      for J := 0 to Frames.Count - 1 do
      begin
        Alive := False;
        for Index := 0 to Entries.Count - 1 do
        begin
          Entry := TEntry(Entries[Index]);
          if (Entry.Own <> nil) and (Entry.Own.Node = TXmlNode(Frames[J])) then
          begin
            Alive := True;
            if Last = nil then
              Last := Entry;
          end;
        end;
        if not Alive then
          Put(FrameOf(TXmlNode(Leaves[I]), TXmlNode(Frames[J])), '');
      end;
      if Last <> nil then
      begin
        { The paragraph around the frames has no block of its own, unless it shows more. }
        Alive := False;
        for Index := 0 to Entries.Count - 1 do
          Alive := Alive or (TEntry(Entries[Index]).Own <> nil) and
            (TEntry(Entries[Index]).Own.Node = TXmlNode(Leaves[I]));
        if not Alive then
          Last.Xml := FramePara(TXmlNode(Leaves[I]), Last);
      end;
    end;
    for I := 0 to Entries.Count - 1 do
    begin
      Entry := TEntry(Entries[I]);
      if Entry.Block.Table = nil then
        WritePara(Entry);
    end;
    HasPlaced := False;
    if Container <> nil then
      Walk(Container);
    if not HasPlaced then
      if Container = nil then
        for I := 0 to Entries.Count - 1 do
        begin
          SetLength(Items, Length(Items) + 1);
          Items[High(Items)].Xml := TEntry(Entries[I]).Xml;
          Items[High(Items)].Entry := TEntry(Entries[I]);
        end
      else
        Take(nil);
    Result := Render(Items, Top);
  finally
    Entries.Free;
    Leaves.Free;
    Frames.Free;
  end;
end;

{ Joins the items, and puts those of lists into lists }
function TOdtWriter.Render(const Items: TItems; Top: Boolean): string;
var
  { The numbers of the lists that are open }
  Open: array of string;
  Lists, Points: TXmlNodes;
  I, J, Level, Section: Integer;
  Entry: TEntry;
  Tag: string;

  procedure CloseTo(Count: Integer);
  var
    K: Integer;
  begin
    for K := High(Open) downto Count do
      Result := Result + '</text:list-item></text:list>';
    SetLength(Open, Count);
  end;

  function Once(Node: TXmlNode; const Other: string): string;
  begin
    if (Node = nil) or (FUsedTags.IndexOf(Node) >= 0) then
      Exit(Other);
    FUsedTags.Add(Node);
    Result := Copy(Node.Source.Text, Node.Start, Node.StartTagEnd - Node.Start);
  end;

  procedure Path;
  var
    Node: TXmlNode;
  begin
    Lists := nil;
    Points := nil;
    if Entry.Own = nil then Exit;
    for Node in Entry.Own.Path do
      if Node.Name = 'text:list' then
        AddNode(Lists, Node)
      else if (Node.Name = 'text:list-item') or (Node.Name = 'text:list-header') then
        AddNode(Points, Node);
  end;

  function ListTag(Depth: Integer): string;
  var
    Node: TXmlNode;
    IsNew: Boolean;
  begin
    Node := nil;
    if (Depth <= High(Lists)) and (Entry.Own.NumId = Entry.NumId) then
      Node := Lists[Depth];
    if (Depth > 0) and (Open[Depth - 1] = Entry.NumId) then
      Exit(Once(Node, '<text:list>'));
    { Which list goes on in which one is found out when all of the text is there. }
    IsNew := (Node = nil) or (FUsedTags.IndexOf(Node) >= 0);
    Result := Once(Node, '<text:list text:style-name="' + EscapeAttribute(ListStyle(
      Entry.NumId)) + '">');
    { It had the style of the one around it. }
    if AttributeIn(Result, 'text:style-name') = '' then
      Insert(' text:style-name="' + EscapeAttribute(ListStyle(Entry.NumId)) + '"', Result,
        Length('<text:list') + 1);
    if Depth = 0 then
      Result := Signed(Result, Entry.NumId, IsNew);
  end;

begin
  Result := '';
  Open := nil;
  Section := -1;
  for I := 0 to High(Items) do
  begin
    Entry := Items[I].Entry;
    if Entry = nil then
    begin
      if Trim(Items[I].Xml) = '' then
      begin
        if Length(Open) = 0 then
          Result := Result + Items[I].Xml;
        Continue;
      end;
      CloseTo(0);
      Result := Result + Items[I].Xml;
      Continue;
    end;
    if Top and (Section <> Entry.Section) then
    begin
      { Text in columns is a section of its own. }
      CloseTo(0);
      if (Section >= 0) and IsWrapped(Section) then
        Result := Result + '</text:section>';
      Section := Entry.Section;
      if IsWrapped(Section) then
        Result := Result + '<text:section text:style-name="' +
          SectionStyle(FSections[Section]) + '" text:name="' + NewName('Section') + '">';
    end;
    Path;
    if Entry.NumId = '' then
    begin
      CloseTo(0);
      Result := Result + Items[I].Xml;
      Continue;
    end;
    Level := EnsureRange(Entry.Level, 0, 8);
    if Entry.IsMore and (Length(Open) > Level) and (Open[Level] = Entry.NumId) then
    begin
      CloseTo(Level + 1);
      Result := Result + Items[I].Xml;
      Continue;
    end;
    CloseTo(Min(Length(Open), Level + 1));
    if (Length(Open) = Level + 1) and (Open[Level] <> Entry.NumId) then
      CloseTo(Level);
    if Length(Open) = Level + 1 then
    begin
      Tag := '<text:list-item>';
      if Level <= High(Points) then
        Tag := Once(Points[Level], Tag);
      Result := Result + '</text:list-item>' + Tag;
      if Pos('<text:list-header', Tag) = 1 then
        Result := Copy(Result, 1, Length(Result) - Length(Tag)) + '<text:list-item>';
    end
    else
      for J := Length(Open) to Level do
      begin
        Tag := ListTag(J);
        Result := Result + Tag;
        SetLength(Open, J + 1);
        Open[J] := Entry.NumId;
        Tag := '<text:list-item>';
        if J <= High(Points) then
          Tag := Once(Points[J], Tag);
        if Pos('<text:list-header', Tag) = 1 then
          Tag := '<text:list-item>';
        Result := Result + Tag;
      end;
    Result := Result + Items[I].Xml;
  end;
  CloseTo(0);
  if Top and (Section >= 0) and IsWrapped(Section) then
    Result := Result + '</text:section>';
end;

{ Says of every list that was made here which one it goes on with, and takes the numbers out }
function TOdtWriter.Linked(const Text: string): string;
var
  At, Behind, First, From, I: Integer;
  NumId, Tag, Id, Other: string;
  Node: TXmlNode;
  IsNew, Found: Boolean;
begin
  Result := '';
  From := 1;
  At := Pos(#1, Text);
  while At > 0 do
  begin
    Behind := Pos(#1, Text, At + 1);
    IsNew := Text[At + 1] = 'n';
    NumId := Copy(Text, At + 2, Behind - At - 2);
    First := At;
    while Text[First] <> '<' do
      Dec(First);
    Tag := Copy(Text, First, At - First);
    Id := AttributeIn(Tag, 'xml:id');
    if IsNew then
    begin
      Found := FLists.IndexOfName('id' + NumId) >= 0;
      Id := FLists.Values['id' + NumId];
      I := -1;
      if (FBridge <> nil) and not Found then
        I := FBridge.Lists.IndexOfName(NumId);
      if I >= 0 then
      begin
        { The list may be in a table that was taken over as a whole. }
        Node := TXmlNode(FBridge.Lists.Objects[I]);
        I := Pos(Copy(Node.Source.Text, Node.Start, Node.StartTagEnd - Node.Start), Text);
        Found := (I > 0) and (I < First);
        if Found then
          Id := Node.Attribute('xml:id');
      end;
      if not Found then
      begin
        Id := NewName('list');
        Tag := Tag + ' xml:id="' + Id + '"';
      end
      else if Id <> '' then
        Tag := Tag + ' text:continue-list="' + EscapeAttribute(Id) + '"'
      else
        Tag := Tag + ' text:continue-numbering="true"';
    end
    else
    begin
      { The list that this one went on with may be gone. }
      Other := AttributeIn(Tag, 'text:continue-list');
      if (Other <> '') and (Pos(' xml:id="' + EscapeAttribute(Other) + '"', Result) = 0) and
        (Pos(' xml:id="' + EscapeAttribute(Other) + '"', Copy(Text, From, First - From)) = 0) then
      begin
        Tag := StringReplace(Tag, ' text:continue-list="' + EscapeAttribute(Other) + '"', '', []);
        Other := FLists.Values['id' + NumId];
        if Other <> '' then
          Tag := Tag + ' text:continue-list="' + EscapeAttribute(Other) + '"';
      end;
    end;
    if FLists.IndexOfName('id' + NumId) < 0 then
      FLists.Add('id' + NumId + #9 + Id);
    Result := Result + Copy(Text, From, First - From) + Tag;
    From := Behind + 1;
    At := Pos(#1, Text, From);
  end;
  Result := Result + Copy(Text, From, MaxInt);
end;

{ Runs in another story leave what is known of the paragraph as it was. }
function TOdtWriter.ComposeStory(Story: TWordStory; Container: TXmlNode; Part: TOdtPart;
  Top: Boolean): string;
var
  OldStory: TWordStory;
  OldPart: TOdtPart;
  OldPara: TWordParaResult;
  OldIndex, OldCount: Integer;
  OldStyle: string;
  OldBase: TOdtOrigin;
  OldBits: array of TBit;
  OldFields: array of record
    Instr: string;
    InResult, IsDone: Boolean;
    Link: string;
  end;
  I: Integer;
begin
  OldStory := FStory;
  OldPart := FPart;
  OldPara := FPara;
  OldIndex := FParaIndex;
  OldStyle := FParaStyle;
  OldBase := FParaBase;
  OldCount := FBitCount;
  OldBits := nil;
  SetLength(OldBits, FBitCount);
  for I := 0 to FBitCount - 1 do
    OldBits[I] := FBits[I];
  OldFields := nil;
  SetLength(OldFields, Length(FFields));
  for I := 0 to High(FFields) do
  begin
    OldFields[I].Instr := FFields[I].Instr;
    OldFields[I].InResult := FFields[I].InResult;
    OldFields[I].IsDone := FFields[I].IsDone;
    OldFields[I].Link := FFields[I].Link;
  end;
  FFields := nil;
  FStory := Story;
  FPart := Part;
  FParaIndex := -1;
  FBitCount := 0;
  try
    Result := Linked(Compose(Story.Blocks, Container, Top));
  finally
    FStory := OldStory;
    FPart := OldPart;
    FPara := OldPara;
    FParaIndex := OldIndex;
    FParaStyle := OldStyle;
    FParaBase := OldBase;
    FBitCount := OldCount;
    for I := 0 to OldCount - 1 do
      FBits[I] := OldBits[I];
    SetLength(FFields, Length(OldFields));
    for I := 0 to High(OldFields) do
    begin
      FFields[I].Instr := OldFields[I].Instr;
      FFields[I].InResult := OldFields[I].InResult;
      FFields[I].IsDone := OldFields[I].IsDone;
      FFields[I].Link := OldFields[I].Link;
    end;
  end;
end;

function TOdtWriter.MarkKeys(Before: TSeen; const Style: string): TOdtRunKeys;
var
  PPr: TXmlNode;
  Props: TOdtProps;
begin
  if Before <> nil then
  begin
    PPr := Before.Data.Node.Child('w:pPr');
    if PPr <> nil then
      PPr := PPr.Child('w:rPr');
    Exit(RunKeysIn(FBefore, Before.Data.Story, Before.Data.Para, PPr, True));
  end;
  Props := TOdtProps.Create;
  try
    FSource.Collect(FSource.Find('paragraph', Style, FPart), TextProps, Props);
    Result := OdtRunKeys(Props, FSource, FPart);
  finally
    Props.Free;
  end;
end;

{ The master page that a style begins, with the number of its first page }
function TOdtWriter.MasterKey(Style: TOdtStyle; const Props: string): string;
var
  All: TOdtProps;
begin
  Result := MasterOf(FSource, Style);
  if Result = '' then
    Exit(#9'-1');
  All := TOdtProps.Create;
  try
    FSource.Collect(Style, Props, All);
    Result := Result + #9 + IntToStr(StrToIntDef(All['style:page-number'], -1));
  finally
    All.Free;
  end;
end;

function TOdtWriter.Fits(const Actual: string; var Wanted: string): Boolean;
begin
  { The first page may leave out that it has the first master page. }
  if Copy(Wanted, 1, 1) = '*' then
  begin
    Delete(Wanted, 1, 1);
    Result := Actual = #9'-1';
    if Result then Exit;
  end;
  Result := Wanted = Actual;
end;

{ A paragraph that is there only for the frames in it }
function TOdtWriter.FramePara(Node: TXmlNode; Entry: TEntry): string;
var
  Style, Wanted, Key: string;
begin
  Style := Node.Attribute('text:style-name');
  Wanted := Entry.Master;
  if Entry.ChecksMaster and
    not Fits(MasterKey(FSource.Find('paragraph', Style, FPart), ParaProps), Wanted) then
  begin
    Key := PlaceKey(Node.Source, Node.Start);
    FTags.Values[Key] := TagWith(Node, ['text:style-name', Derive('paragraph', Style, 'P',
      ParaProps, nil, nil, '-', 0, Wanted)]);
    Result := Copy(Written(Node), Length(Copy(Node.Source.Text, Node.Start,
      Node.StartTagEnd - Node.Start)) + 1, MaxInt);
    if IsDirty(Node) then
      Result := Written(Node)
    else
      Result := FTags.Values[Key] + Result;
    Exit;
  end;
  Result := Written(Node);
end;

{ Drawings and notes }

procedure SizeOf(Drawing: TXmlNode; out Width, Height: Int64);
var
  Frame: TXmlNode;
begin
  Width := 0;
  Height := 0;
  if Drawing = nil then Exit;
  Frame := ChildElement(Drawing, 'wp:inline');
  if Frame = nil then
    Frame := ChildElement(Drawing, 'wp:anchor');
  Frame := ChildElement(Frame, 'wp:extent');
  if Frame = nil then Exit;
  Width := StrToInt64Def(Frame.Attribute('cx'), 0);
  Height := StrToInt64Def(Frame.Attribute('cy'), 0);
end;

function TOdtWriter.SizedXml(Origin: TOdtOrigin; Drawing: TXmlNode): string;
var
  Before: TSeen;
  OldWidth, OldHeight, Width, Height: Int64;
  Item: TXmlNode;
begin
  Before := SeenOf(Origin, 'r');
  if Before = nil then
    Exit(Written(Origin.Node));
  SizeOf(Before.Data.Node.Child('w:drawing'), OldWidth, OldHeight);
  SizeOf(Drawing, Width, Height);
  if (OldWidth = Width) and (OldHeight = Height) then
    Exit(Written(Origin.Node));
  Result := TagWith(Origin.Node, ['svg:width', LengthText(Width / 635), 'svg:height',
    LengthText(Height / 635), 'style:rel-width', '', 'style:rel-height', '']);
  for Item in Origin.Node.Items do
    Result := Result + Written(Item);
  Result := Result + '</' + Origin.Node.Name + '>';
end;

{ The name in the package of the picture behind a relation, which is added when it is new }
function TOdtWriter.PictureName(const Id: string): string;
var
  Target, Extension: string;
  Data: TBytes;
  I: Integer;
begin
  Result := '';
  Target := FDocument.Package.Target(FStory.PartName, Id);
  if Target = '' then Exit;
  Result := FMedia.Values[Target];
  if Result <> '' then Exit;
  Data := FDocument.Package.Read(Target);
  if Length(Data) = 0 then Exit;
  Extension := LowerCase(ExtractFileExt(Target));
  I := 0;
  repeat
    Inc(I);
    Result := 'Pictures/io_' + IntToStr(I) + Extension;
  until (FSource.Archive.IndexOf(Result) < 0) and (FNames.IndexOf(Result) < 0);
  FNames.Add(Result);
  FMedia.Add(Target + #9 + Result);
  SetLength(FPictures, Length(FPictures) + 1);
  FPictures[High(FPictures)] := NamedBytes(Result, Data);
end;

function TOdtWriter.DrawingXml(Item: TXmlNode): string;
var
  Drawing: TWordDrawing;
  Shape: TWordShape;
  Changes: TOdtChanges;
  I: Integer;
  Style, Place, Inside, Name, Color: string;

  function Relation(const Value: string; Horizontal: Boolean): string;
  begin
    if (Value = 'page') then
      Result := 'page'
    else if Pos('argin', Value) > 0 then
      Result := 'page-content'
    else if Value = 'character' then
      Result := 'char'
    else if (Value = 'line') and not Horizontal then
      Result := 'line'
    else
      Result := 'paragraph';
  end;

  function Points(Value: Double): string;
  begin
    Result := LengthText(Value * 20);
  end;

  function ColorIn(Node: TXmlNode; const Other: string): string;
  begin
    Result := '';
    if (Node <> nil) and (Node.Child('a:srgbClr') <> nil) then
      Result := Node.Child('a:srgbClr').Attribute('val')
    else if ColorOf(Other) <> '' then
      Result := ColorOf(Other);
  end;

begin
  Result := '';
  Drawing := TWordDrawing.Create(Item);
  try
    if Drawing.Count = 0 then
      Lose('drawings');
    for I := 0 to Drawing.Count - 1 do
    begin
      Shape := Drawing[I];
      Changes := nil;
      AddChange(Changes, 'style:vertical-pos', 'top');
      AddChange(Changes, 'style:vertical-rel', 'baseline');
      if not Drawing.Inline then
      begin
        Changes := nil;
        AddChange(Changes, 'style:horizontal-pos', IfThen((Drawing.AlignX = 'left') or
          (Drawing.AlignX = 'center') or (Drawing.AlignX = 'right'), Drawing.AlignX,
          'from-left'));
        AddChange(Changes, 'style:horizontal-rel', Relation(Drawing.FromX, True));
        AddChange(Changes, 'style:vertical-pos', IfThen(Drawing.AlignY = 'center', 'middle',
          IfThen((Drawing.AlignY = 'top') or (Drawing.AlignY = 'bottom'), Drawing.AlignY,
          'from-top')));
        AddChange(Changes, 'style:vertical-rel', Relation(Drawing.FromY, False));
        if Drawing.Wrap = wwTopBottom then
          AddChange(Changes, 'style:wrap', 'none')
        else if Drawing.Wrap = wwSquare then
          AddChange(Changes, 'style:wrap', 'dynamic')
        else
        begin
          AddChange(Changes, 'style:wrap', 'run-through');
          AddChange(Changes, 'style:run-through', IfThen(Drawing.Behind, 'background',
            'foreground'));
        end;
        AddChange(Changes, 'fo:margin-top', Points(Drawing.MarginTop));
        AddChange(Changes, 'fo:margin-bottom', Points(Drawing.MarginBottom));
        AddChange(Changes, 'fo:margin-left', Points(Drawing.MarginLeft));
        AddChange(Changes, 'fo:margin-right', Points(Drawing.MarginRight));
      end;
      Place := ' text:anchor-type="as-char"';
      if not Drawing.Inline then
        Place := ' text:anchor-type="char" svg:x="' + Points(Drawing.X + Shape.X) +
          '" svg:y="' + Points(Drawing.Y + Shape.Y) + '"';
      Place := Place + ' svg:width="' + Points(Shape.Width) + '" svg:height="' +
        Points(Shape.Height) + '"';
      Inside := '';
      if Shape.Picture <> '' then
      begin
        Name := PictureName(Shape.Picture);
        if Name = '' then
        begin
          Lose('drawings');
          Continue;
        end;
        Inside := '<draw:image xlink:href="' + EscapeAttribute(Name) +
          '" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>';
      end
      else
      begin
        Color := ColorIn(Shape.Fill, Shape.FillText);
        if Shape.Box <> nil then
        begin
          AddChange(Changes, 'fo:background-color', IfThen(Color = '', 'transparent',
            '#' + LowerCase(Color)));
          Color := ColorIn(Shape.Line, Shape.LineText);
          AddChange(Changes, 'fo:border', IfThen(Shape.LineWidth <= 0, 'none',
            PointText(Shape.LineWidth) + ' solid #' + IfThen(Color = '', '000000',
            LowerCase(Color))));
          AddChange(Changes, 'fo:padding-top', Points(Shape.InsetTop));
          AddChange(Changes, 'fo:padding-left', Points(Shape.InsetLeft));
          AddChange(Changes, 'fo:padding-bottom', Points(Shape.InsetBottom));
          AddChange(Changes, 'fo:padding-right', Points(Shape.InsetRight));
          Inside := ComposeStory(FDocument.BoxStory(Shape.Box, FStory.PartName), nil, FPart,
            False);
          Inside := '<draw:text-box>' + Inside + '</draw:text-box>';
        end
        else
        begin
          AddChange(Changes, 'draw:fill', IfThen(Color = '', 'none', 'solid'));
          if Color <> '' then
            AddChange(Changes, 'draw:fill-color', '#' + LowerCase(Color));
          Color := ColorIn(Shape.Line, Shape.LineText);
          AddChange(Changes, 'draw:stroke', IfThen(Shape.LineWidth <= 0, 'none', 'solid'));
          if Shape.LineWidth > 0 then
          begin
            AddChange(Changes, 'svg:stroke-width', PointText(Shape.LineWidth));
            AddChange(Changes, 'svg:stroke-color', '#' + IfThen(Color = '', '000000',
              LowerCase(Color)));
          end;
          Name := 'rectangle';
          if Shape.Geometry = 'ellipse' then
            Name := 'ellipse'
          else if Shape.Geometry = 'roundRect' then
            Name := 'round-rectangle'
          else if Shape.Geometry = 'line' then
            Name := 'line'
          else if Shape.Geometry <> 'rect' then
            Lose('drawings');
        end;
      end;
      Style := Derive('graphic', '', 'fr', 'style:graphic-properties', Changes);
      Place := ' draw:style-name="' + Style + '" draw:name="' + NewName('Object') + '"' + Place;
      if Inside <> '' then
        Result := Result + '<draw:frame' + Place + '>' + Inside + '</draw:frame>'
      else if Name = 'line' then
        Result := Result + '<draw:custom-shape' + Place + '><draw:enhanced-geometry ' +
          'svg:viewBox="0 0 21600 21600" draw:enhanced-path="M 0 0 L 21600 21600 N"/>' +
          '</draw:custom-shape>'
      else
        Result := Result + '<draw:custom-shape' + Place + '><draw:enhanced-geometry ' +
          'svg:viewBox="0 0 21600 21600" draw:type="' + Name + '"/></draw:custom-shape>';
    end;
  finally
    Drawing.Free;
  end;
end;

function TOdtWriter.NoteXml(Item: TXmlNode): string;
var
  Story: TWordStory;
  IsFoot: Boolean;
  Name: string;
begin
  Result := '';
  IsFoot := Item.Name = 'w:footnoteReference';
  Name := IfThen(IsFoot, 'footnote', 'endnote');
  if IsFoot then
    Story := FDocument.NoteStory(wtFootnote, Item.Attribute('w:id'))
  else
    Story := FDocument.NoteStory(wtEndnote, Item.Attribute('w:id'));
  if (Story = nil) or (Story = FStory) then Exit;
  Result := '<text:note text:id="' + NewName(IfThen(IsFoot, 'ftn', 'edn')) +
    '" text:note-class="' + Name + '"><text:note-citation>' + Item.Attribute('w:id') +
    '</text:note-citation><text:note-body>' + ComposeStory(Story, nil, FPart, False) +
    '</text:note-body></text:note>';
end;

procedure TOdtWriter.WriteNotes;
var
  I, J: Integer;
  Origin: TOdtOrigin;
  Story: TWordStory;
  Body: TXmlNode;
  Text: string;
begin
  for I := 0 to FBridge.Parts.Count - 1 do
    for J := 0 to TOdtOrigins(FBridge.Parts[I]).Count - 1 do
    begin
      Origin := TOdtOrigins(FBridge.Parts[I])[J];
      if (Origin.Kind <> ooNote) or not Origin.Alive then Continue;
      if Origin.Node.Attribute('text:note-class') = 'endnote' then
        Story := FDocument.NoteStory(wtEndnote, Origin.Text)
      else
        Story := FDocument.NoteStory(wtFootnote, Origin.Text);
      Body := Origin.Node.Child('text:note-body');
      if (Story = nil) or (Body = nil) then Continue;
      Text := ComposeStory(Story, Body, Origin.Part, False);
      if Text <> InnerOf(Body) then
        Put(Body, TagOf(Body) + Text + '</text:note-body>');
    end;
end;

{ Bookmarks and the like have a start and an end. When one of them was deleted with the text
  around it, the other one goes too. }
procedure TOdtWriter.DropHalves;

  procedure Look(Node: TXmlNode);
  var
    Item: TXmlNode;
    Origin: TOdtOrigin;
  begin
    for Item in Node.Items do
      if Item.Kind = xnElement then
      begin
        if (Item.Name = 'w:bookmarkStart') or (Item.Name = 'w:r') then
        begin
          Origin := OriginOf(Item);
          if Origin <> nil then
            Origin.Alive := True;
        end;
        if Item.Name <> 'w:r' then
          Look(Item);
      end;
  end;

  function KeyOf(Node: TXmlNode; out IsHalf: Boolean): string;
  var
    Name: string;
  begin
    Result := Node.Name;
    IsHalf := True;
    if Copy(Result, Length(Result) - 5, 6) = '-start' then
      SetLength(Result, Length(Result) - 6)
    else if Copy(Result, Length(Result) - 3, 4) = '-end' then
      SetLength(Result, Length(Result) - 4)
    else
      IsHalf := False;
    for Name in ['text:name', 'office:name', 'text:id', 'text:change-id'] do
      if Node.Has(Name) then
        Exit(Result + #9 + Node.Attribute(Name));
  end;

var
  I, J: Integer;
  Root: TXmlNode;
  Origins: TOdtOrigins;
  Dead: TStringList;
  Key: string;
  IsHalf: Boolean;
begin
  Dead := TStringList.Create;
  try
    Dead.CaseSensitive := True;
    Dead.UseLocale := False;
    Dead.Sorted := True;
    Dead.Duplicates := dupIgnore;
    for I := 0 to FBridge.Parts.Count - 1 do
    begin
      Root := FDocument.Package.Root(TOdtOrigins(FBridge.Parts[I]).PartName);
      if Root <> nil then
        Look(Root);
    end;
    for I := 0 to FBridge.Parts.Count - 1 do
    begin
      Origins := TOdtOrigins(FBridge.Parts[I]);
      for J := 0 to Origins.Count - 1 do
        if (Origins[J].Kind = ooKeep) and not Origins[J].Alive then
          Dead.Add(KeyOf(Origins[J].Node, IsHalf));
    end;
    if Dead.Count = 0 then Exit;
    for I := 0 to FBridge.Parts.Count - 1 do
    begin
      Origins := TOdtOrigins(FBridge.Parts[I]);
      for J := 0 to Origins.Count - 1 do
        if (Origins[J].Kind = ooKeep) and Origins[J].Alive then
        begin
          Key := KeyOf(Origins[J].Node, IsHalf);
          if IsHalf and (Dead.IndexOf(Key) >= 0) then
            Put(Origins[J].Node, '');
        end;
    end;
  finally
    Dead.Free;
  end;
end;

{ Pages }

function TOdtWriter.GeometryOf(const Section: TWordSection; OnPage: Boolean): string;
begin
  with Section do
    Result := Format('%d %d %d %d %d %d %d %d %d %s', [Width, Height, Top, Bottom, Left, Right,
      Header, Footer, Ord(Landscape), PageFormat]) + ' ' + IntToStr(Grid);
  if OnPage and (Length(Section.Columns) > 1) then
    Result := Result + Format(' %d %d', [Length(Section.Columns), Section.Spaces[0]]);
end;

function TOdtWriter.HeadText(Section: Integer; IsHead: Boolean; Kind: THeadKind;
  out Text: string): Boolean;
var
  Name: string;
  Story: TWordStory;
  Origins: TOdtOrigins;
  Root: TXmlNode;
begin
  Text := '';
  Result := False;
  with FSections[Section] do
  begin
    if (Kind = hkFirst) and not TitlePage or (Kind = hkEven) and not FDocument.EvenOdd then Exit;
    if IsHead then
      Name := Headers[HeadKinds[Kind]]
    else
      Name := Footers[HeadKinds[Kind]];
    if (Name = '') or (Kind = hkEven) and ((Name = Headers[whDefault]) or
      (Name = Footers[whDefault])) then Exit;
  end;
  if FHeads.IndexOfName(Name) >= 0 then
  begin
    Text := FHeads.Values[Name];
    Exit(Text <> '');
  end;
  if IsHead then
    Story := FDocument.PartStory(wtHeader, Name)
  else
    Story := FDocument.PartStory(wtFooter, Name);
  if Story = nil then Exit;
  Origins := nil;
  Root := nil;
  if FBridge <> nil then
    Origins := FBridge.OriginsOf(Name);
  if Origins <> nil then
    Root := Origins.Root;
  Text := ComposeStory(Story, Root, opStyles, False);
  FHeads.Add(Name + #9 + Text);
  Result := Text <> '';
end;

procedure TOdtWriter.EditLayout(Layout: TXmlNode; Section: Integer; HasHead, HasFoot: Boolean);
var
  Old: TOdtPage;
  Props, Inner: TXmlNode;
  Changes: TOdtChanges;
  I: Integer;

  function Own(Node: TXmlNode; const Name: string; AtStart: Boolean = False): TXmlNode;
  var
    Found: TXmlNode;
  begin
    Found := Node.Child(Name);
    if Found = nil then
    begin
      Result := FSource.Pool.NewElement(Name, []);
      if AtStart then
        InsertNode(Node.Items, 0, Result)
      else
        AddNode(Node.Items, Result);
    end
    else
    begin
      Result := FSource.Pool.Copy(Found);
      Node.Items[Node.IndexOf(Found)] := Result;
    end;
    Node.ItemsChanged := True;
  end;

  procedure Distance(const Name: string; Old, New: Integer);
  begin
    if Old <> New then
      AddChange(Changes, Name, LengthText(New));
  end;

  procedure Band(const Side, Name, Gap: string; const Old: TOdtBand; Has: Boolean;
    OldPage, OldBand, Page, Band: Integer);
  var
    Height: Integer;
    Style: TXmlNode;
  begin
    if not Old.IsGiven and not Has then
    begin
      Distance('fo:margin-' + Side, OldPage, Page);
      Exit;
    end;
    if Old.IsGiven and (OldPage = Page) and (OldBand = Band) then Exit;
    Distance('fo:margin-' + Side, OldBand, Min(Page, Band));
    Height := Max(0, Page - Min(Page, Band));
    Style := Own(Own(Layout, Name), 'style:header-footer-properties');
    if Old.IsGiven then
    begin
      Style.SetAttribute(Old.HeightName, LengthText(Max(0, Height - Old.Spacing)));
      if Height < Old.Spacing then
        Style.SetAttribute('fo:margin-' + Gap, LengthText(Height));
    end
    else
    begin
      Style.SetAttribute('fo:min-height', LengthText(Height));
      Style.SetAttribute('fo:margin-' + Gap, '0cm');
    end;
  end;

begin
  Old := PageOf(Layout);
  Props := Own(Layout, 'style:page-layout-properties', True);
  Changes := nil;
  with FSections[Section] do
  begin
    Distance('fo:page-width', Old.Width, Width);
    Distance('fo:page-height', Old.Height, Height);
    if Old.Landscape <> Landscape then
      AddChange(Changes, 'style:print-orientation', IfThen(Landscape, 'landscape', 'portrait'));
    Distance('fo:margin-left', Old.Left, Left);
    Distance('fo:margin-right', Old.Right, Right);
    Band('top', 'style:header-style', 'bottom', Old.Head, HasHead, Old.Top, Old.Header, Top,
      Header);
    Band('bottom', 'style:footer-style', 'top', Old.Foot, HasFoot, Old.Bottom, Old.Footer,
      Bottom, Footer);
    if WordNumberFormat(IfThen(Old.Format = '', '1', Old.Format)) <>
      IfThen(PageFormat = '', 'decimal', PageFormat) then
      AddChange(Changes, 'style:num-format', OdtNumberFormat(PageFormat));
    if Old.Grid <> Grid then
      if Grid = 0 then
        AddChange(Changes, 'style:layout-grid-mode', 'none')
      else
      begin
        AddChange(Changes, 'style:layout-grid-mode', 'line');
        AddChange(Changes, 'style:layout-grid-base-height', LengthText(Grid));
        AddChange(Changes, 'style:layout-grid-ruby-height', '0cm');
        AddChange(Changes, 'style:layout-grid-lines',
          IntToStr(Max(1, (Height - Top - Bottom) div Grid)));
        AddChange(Changes, 'style:layout-grid-print', 'false');
        AddChange(Changes, 'style:layout-grid-display', 'false');
      end;
    Change(Props, Changes);
    I := 1;
    if FWorks[Section].OnPage then
      I := Max(1, Length(Columns));
    if (I <> Old.Columns) or (I > 1) and (Spaces[0] <> Old.Gap) then
    begin
      Inner := Own(Props, 'style:columns', True);
      Inner.Items := nil;
      Inner.ItemsChanged := True;
      Inner.SetAttribute('fo:column-count', IntToStr(I));
      if I > 1 then
        Inner.SetAttribute('fo:column-gap', LengthText(Spaces[0]))
      else
        Inner.RemoveAttribute('fo:column-gap');
    end;
  end;
end;

{ Gives a master page what a section needs, or a copy of it }
function TOdtWriter.MasterFor(Section: Integer; Source: TXmlNode; InPlace: Boolean): string;
var
  Next, Copied, Layout: TXmlNode;
  LayoutName, NewLayout: string;
  Shared: Boolean;
  I: Integer;
  Style: TOdtStyle;

  procedure PutHead(Node: TXmlNode; const Name: string; Has: Boolean; const Text: string);
  const
    Order: array[0..5] of string = ('style:header', 'style:header-left', 'style:header-first',
      'style:footer', 'style:footer-left', 'style:footer-first');
  var
    Old, New: TXmlNode;
    I, At, Rank: Integer;
  begin
    Old := Node.Child(Name);
    if (Old <> nil) and (Old.Attribute('style:display') = 'false') and not Has then Exit;
    if not Has then
    begin
      if Old <> nil then
        RemoveNodes(Node.Items, Node.IndexOf(Old), 1);
      Node.ItemsChanged := Node.ItemsChanged or (Old <> nil);
      Exit;
    end;
    if Old <> nil then
    begin
      if (InnerOf(Old) = Text) and (Old.Attribute('style:display') <> 'false') then Exit;
      New := FSource.Pool.NewRaw(Closed(TagWith(Old, ['style:display', '']), Name, Text),
        xnMarkup);
      Node.Items[Node.IndexOf(Old)] := New;
    end
    else
    begin
      New := FSource.Pool.NewRaw(Closed('<' + Name + '>', Name, Text), xnMarkup);
      Rank := IndexStr(Name, Order);
      At := 0;
      for I := 0 to High(Node.Items) do
        if InRange(IndexStr(Node.Items[I].Name, Order), 0, Rank - 1) then
          At := I + 1;
      InsertNode(Node.Items, At, New);
      { So that the next one finds its place }
      New.Name := Name;
    end;
    Node.ItemsChanged := True;
  end;

  procedure Heads(Node: TXmlNode; HasFirst, HasRest: Boolean; const First: string);
  var
    Header: Boolean;
    Name: string;
  begin
    for Header := False to True do
    begin
      Name := IfThen(Header, 'style:header', 'style:footer');
      with FWorks[Section] do
      begin
        if HasRest then
        begin
          PutHead(Node, Name, HasText[Header, hkDefault], Texts[Header, hkDefault]);
          PutHead(Node, Name + '-left', HasText[Header, hkEven], Texts[Header, hkEven]);
        end;
        if HasFirst then
          PutHead(Node, Name + First, HasText[Header, hkFirst] or (First <> '') and
            FSections[Section].TitlePage and HasText[Header, hkDefault], Texts[Header, hkFirst]);
      end;
    end;
  end;

begin
  Next := nil;
  if Source.Attribute('style:next-style-name', Source.Attribute('style:name')) <>
    Source.Attribute('style:name') then
    Next := FSource.FindNode('style:master-page', Source.Attribute('style:next-style-name'),
      opStyles);
  LayoutName := Source.Attribute('style:page-layout-name');
  Layout := FSource.FindNode('style:page-layout', LayoutName, opStyles);
  Shared := not InPlace;
  for I := 0 to FSource.Styles.Count - 1 do
  begin
    Style := TOdtStyle(FSource.Styles[I]);
    if (Style.Family = 'style:master-page') and (Style.Node <> Source) and (Style.Node <> Next) and
      (Style.Node.Attribute('style:page-layout-name') = LayoutName) then
      Shared := True;
  end;
  if (Next <> nil) and not InPlace then
  begin
    Source := Next;
    Next := nil;
  end;
  Copied := FSource.Pool.Copy(Source);
  NewLayout := '';
  if (FWorks[Section].Before < 0) or (GeometryOf(FSections[Section],
    FWorks[Section].OnPage) <> GeometryOf(FBefore.Sections[FWorks[Section].Before],
    FWorks[Section].OnPage)) or (FWorks[Section].HasText[True, hkDefault] and
    not PageOf(Layout).Head.IsGiven) or (FWorks[Section].HasText[False, hkDefault] and
    not PageOf(Layout).Foot.IsGiven) then
    if Layout <> nil then
    begin
      Layout := FSource.Pool.Copy(Layout);
      EditLayout(Layout, Section, FWorks[Section].HasText[True, hkDefault] or
        FWorks[Section].HasText[True, hkFirst], FWorks[Section].HasText[False, hkDefault] or
        FWorks[Section].HasText[False, hkFirst]);
      if Shared then
      begin
        NewLayout := NewName(LayoutName);
        Layout.SetAttribute('style:name', NewLayout);
        FNewStyles[opStyles] := FNewStyles[opStyles] + Layout.Write;
        Copied.SetAttribute('style:page-layout-name', NewLayout);
      end
      else
        Put(FSource.FindNode('style:page-layout', LayoutName, opStyles), Layout.Write);
    end;
  Result := Source.Attribute('style:name');
  if Next <> nil then
  begin
    { The first page has a master page of its own. }
    Heads(Copied, True, False, '');
    if Copied.Write <> Source.Write then
      Put(Source, Copied.Write);
    Copied := FSource.Pool.Copy(Next);
    Heads(Copied, False, True, '');
    if (NewLayout <> '') and (Next.Attribute('style:page-layout-name') = LayoutName) then
      Copied.SetAttribute('style:page-layout-name', NewLayout);
    if Copied.Write <> Next.Write then
      Put(Next, Copied.Write);
    Exit;
  end;
  Heads(Copied, True, True, '-first');
  if InPlace then
  begin
    if Copied.Write <> Source.Write then
      Put(Source, Copied.Write);
    Exit;
  end;
  Result := NewName(IfThen(Result = 'Standard', 'MP', Result));
  Copied.SetAttribute('style:name', Result);
  Copied.RemoveAttribute('style:display-name');
  Copied.RemoveAttribute('style:next-style-name');
  FNewMasters := FNewMasters + Copied.Write;
end;

procedure TOdtWriter.PlanSections;
var
  I, J, First, Count: Integer;
  Origin: TOdtOrigin;
  Header, IsSame, IsKept: Boolean;
  Kind: THeadKind;
  Sources: TStringList;
  Changed: array of Boolean;
  Done: TStringList;
  Text, Name: string;
  Node, Next: TXmlNode;

  { Whether the texts at the edges are those of the file }
  function HeadsChanged(Section: Integer; Node, Next: TXmlNode): Boolean;
  var
    Header: Boolean;
    Kind: THeadKind;
    Old: TXmlNode;
    Name: string;
  begin
    Result := False;
    for Header := False to True do
      for Kind := Low(THeadKind) to High(THeadKind) do
        with FWorks[Section] do
        begin
          Name := IfThen(Header, 'style:header', 'style:footer');
          if (Next <> nil) and (Kind = hkFirst) then
            Old := ChildElement(Node, Name)
          else if Next <> nil then
            Old := ChildElement(Next, Name + IfThen(Kind = hkEven, '-left'))
          else
            Old := ChildElement(Node, Name + IfThen(Kind = hkEven, '-left',
              IfThen(Kind = hkFirst, '-first')));
          if (Old <> nil) and (Old.Attribute('style:display') = 'false') then
            Old := nil;
          if (InnerOf(Old) <> Texts[Header, Kind]) then
            Exit(True);
        end;
  end;

begin
  FSections := FDocument.Sections;
  Count := Length(FSections);
  SetLength(FWorks, Count);
  SetLength(Changed, Count);
  FFirstMaster := FirstMasterOf(FSource);
  Sources := TStringList.Create;
  Done := TStringList.Create;
  try
    Done.CaseSensitive := True;
    Done.NameValueSeparator := #9;
    for I := 0 to Count - 1 do
    begin
      Origin := OriginOf(FSections[I].Node);
      if (Origin <> nil) and (Origin.Kind <> ooSection) then
        Origin := nil;
      FWorks[I] := Default(TSectionWork);
      FWorks[I].Origin := Origin;
      FWorks[I].Before := -1;
      if Origin <> nil then
      begin
        for J := 0 to High(FBefore.Sections) do
          if (FBefore.Sections[J].Node <> nil) and
            (FBefore.Sections[J].Node.Start = Origin.Start) then
            FWorks[I].Before := J;
        Sources.Add(Origin.Master);
      end
      else if I > 0 then
        Sources.Add(Sources[I - 1])
      else
        Sources.Add(FFirstMaster);
      FWorks[I].OnPage := True;
      if (Origin <> nil) and (Origin.Node <> nil) then
      begin
        FWorks[I].OnPage := False;
        if Length(FSections[I].Columns) <>
          Length(FBefore.Sections[FWorks[I].Before].Columns) then
          FTags.Add(PlaceKey(Origin.Node.Source, Origin.Node.Start) + #9 + TagWith(Origin.Node,
            ['text:style-name', SectionStyle(FSections[I])]));
      end
      else if Length(FSections[I].Columns) > 1 then
        FWorks[I].OnPage := ((I = 0) or (FSections[I].Start <> 'continuous')) and
          ((I = Count - 1) or (FSections[I + 1].Start <> 'continuous'));
      for Header := False to True do
        for Kind := Low(THeadKind) to High(THeadKind) do
          with FWorks[I] do
            HasText[Header, Kind] := HeadText(I, Header, Kind, Texts[Header, Kind]);
      Text := GeometryOf(FSections[I], FWorks[I].OnPage) + ' ' +
        IntToStr(Ord(FSections[I].TitlePage));
      for Header := False to True do
        for Kind := Low(THeadKind) to High(THeadKind) do
          Text := Text + #1 + FWorks[I].Texts[Header, Kind];
      FWorks[I].Signature := StringReplace(Text, #9, ' ', [rfReplaceAll]);
      Node := FSource.FindNode('style:master-page', Sources[I], opStyles);
      Next := nil;
      if (Node <> nil) and (Node.Attribute('style:next-style-name') <> '') and
        (Node.Attribute('style:next-style-name') <> Sources[I]) then
        Next := FSource.FindNode('style:master-page', Node.Attribute('style:next-style-name'),
          opStyles);
      Changed[I] := (FWorks[I].Before < 0) or
        (GeometryOf(FSections[I], FWorks[I].OnPage) <> GeometryOf(
        FBefore.Sections[FWorks[I].Before], FWorks[I].OnPage)) or
        (FSections[I].TitlePage <> FBefore.Sections[FWorks[I].Before].TitlePage) or
        HeadsChanged(I, Node, Next);
      FWorks[I].Master := Sources[I];
    end;
    for I := 0 to Count - 1 do
    begin
      if not Changed[I] then Continue;
      Node := FSource.FindNode('style:master-page', Sources[I], opStyles);
      if Node = nil then Continue;
      Name := Done.Values[Sources[I] + #1 + FWorks[I].Signature];
      if Name <> '' then
      begin
        FWorks[I].Master := Name;
        Continue;
      end;
      { The master page itself is for those that stay as they were, or else for the first. }
      IsKept := False;
      IsSame := False;
      First := -1;
      for J := 0 to Count - 1 do
        if Sources[J] = Sources[I] then
        begin
          if First < 0 then
            First := J;
          if not Changed[J] then
          begin
            IsKept := True;
            IsSame := IsSame or (FWorks[J].Signature = FWorks[I].Signature);
          end;
        end;
      if IsSame then
        Name := Sources[I]
      else
        Name := MasterFor(I, Node, not IsKept and (First = I));
      Done.Add(Sources[I] + #1 + FWorks[I].Signature + #9 + Name);
      FWorks[I].Master := Name;
    end;
  finally
    Sources.Free;
    Done.Free;
  end;
end;

function TOdtWriter.WantedMaster(Section: Integer; IsFirst: Boolean): string;
begin
  if (Section > 0) and not IsFirst and (FSections[Section].Start = 'continuous') then
  begin
    if FWorks[Section].Master <> FWorks[Section - 1].Master then
      Lose('columns');
    Exit(#9'-1');
  end;
  Result := FWorks[Section].Master + #9 + IntToStr(FSections[Section].PageStart);
  if IsFirst and (Result = FFirstMaster + #9'-1') then
    Result := '*' + Result;
end;

{ Text in columns on a page with others gets a section around it. }
function TOdtWriter.IsWrapped(Section: Integer): Boolean;
begin
  Result := not FWorks[Section].OnPage and (Length(FSections[Section].Columns) > 1) and
    ((FWorks[Section].Origin = nil) or (FWorks[Section].Origin.Node = nil));
end;

function TOdtWriter.SectionStyle(const Section: TWordSection): string;
var
  Text: string;
begin
  Result := NewName('Sect');
  Text := '<style:style style:name="' + Result + '" style:family="section">' +
    '<style:section-properties text:dont-balance-text-columns="false"><style:columns ' +
    'fo:column-count="' + IntToStr(Max(1, Length(Section.Columns))) + '"';
  if Length(Section.Columns) > 1 then
    Text := Text + ' fo:column-gap="' + LengthText(Section.Spaces[0]) + '"';
  FNewStyles[opContent] := FNewStyles[opContent] + Text +
    '/></style:section-properties></style:style>';
end;

{ The file }

const
  Spaces: array[0..21] of string = (
    'office', 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
    'style', 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
    'text', 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
    'table', 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
    'draw', 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0',
    'fo', 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
    'svg', 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
    'xlink', 'http://www.w3.org/1999/xlink',
    'dc', 'http://purl.org/dc/elements/1.1/',
    'meta', 'urn:oasis:names:tc:opendocument:xmlns:meta:1.0',
    'config', 'urn:oasis:names:tc:opendocument:xmlns:config:1.0');

function BlankOdt(DefaultTab: Integer; NowUtc: TDateTime): TBytes;
const
  Head = '<?xml version="1.0" encoding="UTF-8"?>'#10;
  Files: array[0..3] of string = ('content.xml', 'styles.xml', 'meta.xml', 'settings.xml');
  { LibreOffice lays the text out like Word with these. }
  LikeWord: array[0..12] of string = ('AddParaTableSpacing', 'AddParaTableSpacingAtStart',
    'AddParaSpacingToTableCells', 'AddParaLineSpacingToTableCells', 'AddExternalLeading',
    'TableRowKeep', 'PropLineSpacingShrinksFirstLine', 'MsWordCompTrailingBlanks',
    'TabOverMargin', 'ConsiderTextWrapOnObjPos', 'HeaderSpacingBelowLastPara',
    'CollapseEmptyCellPara', 'ClippedPictures');
var
  Names, Manifest, Settings, Name: string;
  I: Integer;
begin
  Names := '';
  I := 0;
  while I < High(Spaces) do
  begin
    Names := Names + ' xmlns:' + Spaces[I] + '="' + Spaces[I + 1] + '"';
    Inc(I, 2);
  end;
  Names := Names + ' office:version="1.3">';
  Manifest := Head + '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:' +
    'xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" ' +
    'manifest:version="1.3" manifest:media-type="' + OdtMimeType + '"/>';
  for Name in Files do
    Manifest := Manifest + '<manifest:file-entry manifest:full-path="' + Name +
      '" manifest:media-type="text/xml"/>';
  Settings := '';
  for Name in LikeWord do
    Settings := Settings + '<config:config-item config:name="' + Name +
      '" config:type="boolean">true</config:config-item>';
  Result := BuildZip([NamedBytes('mimetype', OdtMimeType),
    NamedBytes('content.xml', Head + '<office:document-content' + Names +
    '<office:font-face-decls></office:font-face-decls><office:automatic-styles>' +
    '</office:automatic-styles><office:body><office:text></office:text></office:body>' +
    '</office:document-content>'),
    NamedBytes('styles.xml', Head + '<office:document-styles' + Names +
    '<office:font-face-decls></office:font-face-decls><office:styles><style:default-style ' +
    'style:family="paragraph"><style:paragraph-properties style:tab-stop-distance="' +
    LengthText(DefaultTab) + '"/><style:text-properties/></style:default-style>' +
    '<style:default-style style:family="table"><style:table-properties ' +
    'table:border-model="collapsing"/></style:default-style></office:styles>' +
    '<office:automatic-styles><style:page-layout style:name="Mpm1">' +
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" ' +
    'style:num-format="1" style:print-orientation="portrait" fo:margin-top="2.54cm" ' +
    'fo:margin-bottom="2.54cm" fo:margin-left="2.54cm" fo:margin-right="2.54cm"/>' +
    '</style:page-layout></office:automatic-styles><office:master-styles>' +
    '<style:master-page style:name="Standard" style:page-layout-name="Mpm1">' +
    '</style:master-page></office:master-styles></office:document-styles>'),
    NamedBytes('meta.xml', Head + '<office:document-meta' + Names +
    '<office:meta><meta:generator>ArtiOffice</meta:generator><meta:creation-date>' +
    FormatDateTime('yyyy"-"mm"-"dd"T"hh":"nn":"ss', NowUtc) +
    '</meta:creation-date></office:meta></office:document-meta>'),
    NamedBytes('settings.xml', Head + '<office:document-settings' + Names +
    '<office:settings><config:config-item-set config:name="ooo:configuration-settings">' +
    Settings + '</config:config-item-set></office:settings></office:document-settings>'),
    NamedBytes('META-INF/manifest.xml', Manifest + '</manifest:manifest>')], NowUtc);
end;

{ A part of the file with all that is new in it }
function TOdtWriter.Finished(Part: TOdtPart; const Body: string): string;
var
  Root, Group, Item: TXmlNode;
  Text, Added, Tag, Name: string;
  Seen: TStringList;
  I: Integer;

  function AddedTo(const Name: string): string;
  begin
    Result := '';
    if Name = 'office:font-face-decls' then
      Result := FNewFaces[Part]
    else if Name = 'office:automatic-styles' then
      Result := FNewStyles[Part]
    else if Part = opStyles then
      if Name = 'office:styles' then
        Result := FNewCommon
      else if Name = 'office:master-styles' then
        Result := FNewMasters;
  end;

  { Groups that the file does not have yet }
  procedure Missing(const Before: string);
  const
    Order: array[0..3] of string = ('office:font-face-decls', 'office:styles',
      'office:automatic-styles', 'office:master-styles');
  var
    Name: string;
  begin
    for Name in Order do
    begin
      if Name = Before then Exit;
      if (Seen.IndexOf(Name) < 0) and (AddedTo(Name) <> '') and (Root.Child(Name) = nil) then
      begin
        Text := Text + '<' + Name + '>' + AddedTo(Name) + '</' + Name + '>';
        Seen.Add(Name);
      end;
    end;
  end;

begin
  Root := FSource.Roots[Part];
  Text := '';
  Seen := TStringList.Create;
  try
    for Group in Root.Items do
    begin
      if Group.Kind <> xnElement then
      begin
        Text := Text + Group.Write;
        Continue;
      end;
      if (Group.Name <> 'office:scripts') and (Group.Name <> 'office:settings') then
        Missing(Group.Name);
      if (Part = opContent) and (Group.Name = 'office:body') then
      begin
        Text := Text + TagOf(Group);
        for Item in Group.Items do
          if Item = FSource.Text then
            Text := Text + TagOf(Item) + Body + '</' + Item.Name + '>'
          else
            Text := Text + Item.Write;
        Text := Text + '</' + Group.Name + '>';
        Continue;
      end;
      Added := AddedTo(Group.Name);
      if Added = '' then
        Text := Text + Written(Group)
      else
      begin
        Text := Text + TagOf(Group);
        for Item in Group.Items do
          Text := Text + Written(Item);
        Text := Text + Added + '</' + Group.Name + '>';
      end;
    end;
    Missing('');
  finally
    Seen.Free;
  end;
  Tag := Copy(Root.Source.Text, Root.Start, Root.StartTagEnd - Root.Start);
  I := 0;
  while I < High(Spaces) do
  begin
    Name := Spaces[I];
    if (Pos(' xmlns:' + Name + '=', Tag) = 0) and ((Pos('<' + Name + ':', Text) > 0) or
      (Pos(' ' + Name + ':', Text) > 0)) then
      Insert(' xmlns:' + Name + '="' + Spaces[I + 1] + '"', Tag, Length(Tag));
    Inc(I, 2);
  end;
  Result := Copy(Root.Source.Text, 1, Root.Start - 1) + Tag + Text +
    Copy(Root.Source.Text, Root.EndTagStart, MaxInt);
end;

function TOdtWriter.Write(NowUtc: TDateTime): TBytes;
var
  Body, Text, Name: string;
  Part: TOdtPart;
  Files: array of TNamedBytes;
  Style, I: Integer;
  Data: TBytes;

  procedure Add(const Item: TNamedBytes);
  begin
    SetLength(Files, Length(Files) + 1);
    Files[High(Files)] := Item;
  end;

begin
  if FBridge <> nil then
  begin
    FSource := FBridge.Source;
    FBefore := TWordDocument.Create(FBridge.Bytes);
  end
  else
    FSource := TOdtFile.Create(BlankOdt(FDocument.DefaultTab, NowUtc));
  for Style := 0 to FSource.Styles.Count - 1 do
    FNames.Add(TOdtStyle(FSource.Styles[Style]).Name);
  if FBridge <> nil then
  begin
    LearnAll;
    DropHalves;
    WriteNotes;
  end;
  PlanSections;
  Body := ComposeStory(FDocument.Body, FSource.Text, opContent, True);
  if (FBridge <> nil) and (Body = InnerOf(FSource.Text)) and (FReplace.Count = 0) and
    (FNewStyles[opStyles] = '') and (FNewCommon = '') and (FNewMasters = '') then
    Exit(FSource.Bytes);
  Files := nil;
  for Part := Low(TOdtPart) to High(TOdtPart) do
  begin
    Text := Finished(Part, Body);
    if FSource.Roots[Part].Source.Text <> Text then
      Add(NamedBytes(PartNames[Part], Text));
  end;
  if (Length(FPictures) > 0) and FSource.Archive.Read('META-INF/manifest.xml', Data) then
  begin
    Text := '';
    for I := 0 to High(FPictures) do
    begin
      Add(FPictures[I]);
      Name := Copy(ExtractFileExt(FPictures[I].Name), 2, 9);
      if Name = 'jpg' then
        Name := 'jpeg';
      Text := Text + '<manifest:file-entry manifest:full-path="' + FPictures[I].Name +
        '" manifest:media-type="image/' + Name + '"/>';
    end;
    Body := TextOfBytes(Data);
    I := RPos('</', Body);
    if I > 0 then
      Insert(Text, Body, I);
    Add(NamedBytes('META-INF/manifest.xml', Body));
  end;
  Result := FSource.Archive.Rewrite(Files, NowUtc);
end;

function WriteOdt(Document: TWordDocument; Bridge: TOdtBridge; NowUtc: TDateTime;
  Losses: TStrings): TBytes;
var
  Writer: TOdtWriter;
begin
  Writer := TOdtWriter.Create(Document, Bridge, Losses);
  try
    Result := Writer.Write(NowUtc);
  finally
    Writer.Free;
  end;
end;

end.
