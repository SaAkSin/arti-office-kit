{ Turns an OpenDocument text into a file of Word that the editor can open, and remembers which
  element of the one became which element of the other. With that Office.Odt.Writer puts changes
  back into the file that was opened. }
unit Office.Odt.Reader;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Office.Drawio.Xml, Office.Word.Types, Office.Odt.Files;

type
  TOdtOriginKind = (ooPara, ooTable, ooRow, ooCell, ooRun,
    { An element that shows some text, such as a date }
    ooField,
    { Something without text, at the place of a hidden bookmark }
    ooKeep,
    ooDrawing, ooNote,
    { An empty paragraph that only Word needs }
    ooEmpty,
    ooSection);

  TOdtOrigins = class;

  TOdtOrigin = class
  public
    Kind: TOdtOriginKind;
    { Where the element of Word begins in the text of its part }
    Start: Integer;
    { The element of the OpenDocument text }
    Node: TXmlNode;
    { Of a paragraph or a table: the elements from the one that holds the text down to it, with
      it. Of letters: the spans and links around them, from the paragraph on. }
    Path: TXmlNodes;
    { The text of a field, or the number of a note }
    Text: string;
    { The list that the paragraph is in, or empty, and its level }
    NumId: string;
    Level: Integer;
    { It is a further paragraph of an item, without a number. }
    IsMore: Boolean;
    { The name of the master page of a section }
    Master: string;
    Part: TOdtPart;
    Owner: TOdtOrigins;
    { For the writer: it is in the document still, and it was written. }
    Alive, Used: Boolean;
  end;

  { The origins of one part, in the order of their places }
  TOdtOrigins = class
  private
    FList: TObjectList;
    function GetItem(Index: Integer): TOdtOrigin;
    function GetCount: Integer;
  public
    PartName: string;
    { The element that holds the text of a header or a footer }
    Root: TXmlNode;
    constructor Create(const APartName: string);
    destructor Destroy; override;
    function Add(Kind: TOdtOriginKind; Start: Integer; Node: TXmlNode): TOdtOrigin;
    { The origin of the element that was read from this place, or nil }
    function Find(Start: Integer): TOdtOrigin;
    property Count: Integer read GetCount;
    property Items[Index: Integer]: TOdtOrigin read GetItem; default;
  end;

  { What the reader found, for the writer }
  TOdtBridge = class
  public
    Source: TOdtFile;
    { The file of Word }
    Bytes: TBytes;
    { Objects are TOdtOrigins. }
    Parts: TObjectList;
    { Names of styles, as id=name. The separator is a tab. }
    Styles: TStringList;
    { The style of the list with a number, in the same way. Objects are the elements of the
      first lists with them. }
    Lists: TStringList;
    constructor Create;
    destructor Destroy; override;
    function OriginsOf(const PartName: string): TOdtOrigins;
  end;

{ Raises EOdtFile, EZipError or EXmlError. The result owns the source. }
function ReadOdt(const Bytes: TBytes; NowUtc: TDateTime): TOdtBridge;

{ Whether the inside of an element is more text of the same flow }
function IsOdtContainer(Node: TXmlNode): Boolean;
{ The master page of a text that names none }
function FirstMasterOf(Source: TOdtFile): string;
{ The master page that begins with a style, or empty }
function MasterOf(Source: TOdtFile; Style: TOdtStyle): string;

type
  TOdtBand = record
    IsGiven: Boolean;
    Height, Spacing: Integer;
    HeightName: string;
  end;
  { In twips, as Word measures them }
  TOdtPage = record
    Width, Height, Top, Bottom, Left, Right, Header, Footer, Columns, Gap: Integer;
    { How far the lines of the grid are apart that the text stands on. 0 without }
    Grid: Integer;
    Landscape: Boolean;
    Format: string;
    Head, Foot: TOdtBand;
  end;

function PageOf(Layout: TXmlNode): TOdtPage;
{ "decimal" for "1" and so on }
function WordNumberFormat(const Format: string): string;
function OdtNumberFormat(const Format: string): string;

implementation

uses
  Math, StrUtils, Office.ZipArchive, Office.Word.Blank, Office.Word.Package;

const
  NumberFormats: array[0..10, 0..1] of string = (('1', 'decimal'), ('a', 'lowerLetter'),
    ('A', 'upperLetter'), ('i', 'lowerRoman'), ('I', 'upperRoman'),
    ('가, 나, 다, ...', 'ganada'), ('ㄱ, ㄴ, ㄷ, ...', 'chosung'),
    ('①, ②, ③, ...', 'decimalEnclosedCircle'), ('일, 이, 삼, ...', 'koreanDigital'),
    ('一, 二, 三, ...', 'ideographTraditional'), ('', 'none'));
  { Elements whose inside is more text of the same flow }
  Containers: array[0..13] of string = ('text:section', 'text:table-of-content',
    'text:index-body', 'text:index-title', 'text:illustration-index', 'text:table-index',
    'text:object-index', 'text:user-index', 'text:alphabetical-index', 'text:bibliography',
    'text:numbered-paragraph', 'text:list-item', 'text:list-header', 'text:list');
  { Twips to the units of drawings }
  EmuPerTwip = 635;

type
  { A part that is being written }
  TPartText = class
  public
    Text: string;
    Origins: TOdtOrigins;
    Relations: string;
    Links: Integer;
    constructor Create(const Name: string);
    destructor Destroy; override;
    procedure Add(const Piece: string);
    function Mark(Kind: TOdtOriginKind; Node: TXmlNode): TOdtOrigin;
    function Relate(const Kind, Target: string; External: Boolean = False): string;
  end;

  TListState = record
    NumId: string;
    Style: string;
    { -1 outside of lists }
    Level: Integer;
    { The next paragraph is the first one of an item. }
    IsNew: Boolean;
  end;

  TSectionPlan = record
    Master: string;
    { The number of the first page, or -1 }
    Start: Integer;
    { The text:section with columns, or nil }
    Columns: TXmlNode;
    Kind: string;
  end;

  TOdtReader = class
  private
    FBridge: TOdtBridge;
    FSource: TOdtFile;
    FPart: TOdtPart;
    FOut, FBody, FFootnotes, FEndnotes: TPartText;
    FParts: TObjectList;
    { No origins inside of shapes }
    FSilent: Integer;
    FEntries: array of TNamedBytes;
    FTypes: string;
    FMedia, FRunCache, FListStyles, FHeaders: TStringList;
    FAbstracts, FNumbers, FStyleText: string;
    FLastNumbers: TStringList;
    FListIds: TStringList;
    FBookmarks, FDrawings, FNotes: Integer;
    { The paragraphs that a section ends with, and the texts of the sections }
    FBreaks: TList;
    FBreakSections: TStringList;
    { What each of them comes from }
    FPages: array of TSectionPlan;
    { Which headers and footers a section before has }
    FGiven: TStringList;
    FAnyLeft: Boolean;
    FLastSpace: Boolean;
    { Around the text that is being read }
    FParaStyle: TOdtStyle;
    FChain: TXmlNodes;
    procedure AddEntry(const Name, Text, ContentType: string);
    function Track(Kind: TOdtOriginKind; Node: TXmlNode): TOdtOrigin;
    procedure FindSections;
    procedure AddSection(Index: Integer);
    procedure EndSection(Index: Integer);
    function SectionXml(const Plan: TSectionPlan): string;
    function ColumnsOf(Node: TXmlNode): TXmlNode;
    function HeaderPart(Node: TXmlNode; Header: Boolean): string;
    procedure ReadStyles;
    function StyleId(Style: TOdtStyle): string;
    function RunXml: string;
    function OpenList(Node: TXmlNode; const State: TListState): TListState;
    function LevelXml(Level: TXmlNode; Depth: Integer): string;
    procedure Flow(Node: TXmlNode; const Path: TXmlNodes; var State: TListState);
    procedure Paragraph(Node: TXmlNode; const Path: TXmlNodes; var State: TListState);
    procedure FramedTables(Node: TXmlNode; const Path: TXmlNodes; var State: TListState);
    procedure Inside(Node: TXmlNode);
    procedure Letters(const Text: string);
    procedure Run(Kind: TOdtOriginKind; Node: TXmlNode; const Item: string; const Text: string = '');
    procedure Keep(Node: TXmlNode);
    procedure Note(Node: TXmlNode);
    procedure Drawing(Node: TXmlNode);
    function ShapeXml(Node, Style: TXmlNode; Props: TOdtProps; Width, Height: Integer): string;
    function MediaOf(const Href: string): string;
    procedure Table(Node: TXmlNode; const Path: TXmlNodes; const Align: string);
    procedure Pack(NowUtc: TDateTime);
  public
    constructor Create(ABridge: TOdtBridge);
    destructor Destroy; override;
    procedure Read(NowUtc: TDateTime);
  end;

{ TOdtOrigins }

constructor TOdtOrigins.Create(const APartName: string);
begin
  inherited Create;
  PartName := APartName;
  FList := TObjectList.Create(True);
end;

destructor TOdtOrigins.Destroy;
begin
  FList.Free;
  inherited Destroy;
end;

function TOdtOrigins.GetItem(Index: Integer): TOdtOrigin;
begin
  Result := TOdtOrigin(FList[Index]);
end;

function TOdtOrigins.GetCount: Integer;
begin
  Result := FList.Count;
end;

function TOdtOrigins.Add(Kind: TOdtOriginKind; Start: Integer; Node: TXmlNode): TOdtOrigin;
begin
  Result := TOdtOrigin.Create;
  Result.Kind := Kind;
  Result.Start := Start;
  Result.Node := Node;
  Result.Owner := Self;
  FList.Add(Result);
end;

function TOdtOrigins.Find(Start: Integer): TOdtOrigin;
var
  Low, High, Middle: Integer;
begin
  Low := 0;
  High := FList.Count - 1;
  while Low <= High do
  begin
    Middle := (Low + High) div 2;
    Result := TOdtOrigin(FList[Middle]);
    if Result.Start = Start then Exit;
    if Result.Start < Start then
      Low := Middle + 1
    else
      High := Middle - 1;
  end;
  Result := nil;
end;

{ TOdtBridge }

constructor TOdtBridge.Create;
begin
  inherited Create;
  Parts := TObjectList.Create(True);
  Styles := TStringList.Create;
  Styles.NameValueSeparator := #9;
  Lists := TStringList.Create;
  Lists.NameValueSeparator := #9;
end;

destructor TOdtBridge.Destroy;
begin
  Parts.Free;
  Styles.Free;
  Lists.Free;
  Source.Free;
  inherited Destroy;
end;

function TOdtBridge.OriginsOf(const PartName: string): TOdtOrigins;
var
  I: Integer;
begin
  for I := 0 to Parts.Count - 1 do
    if TOdtOrigins(Parts[I]).PartName = PartName then
      Exit(TOdtOrigins(Parts[I]));
  Result := nil;
end;

{ TPartText }

constructor TPartText.Create(const Name: string);
begin
  inherited Create;
  Origins := TOdtOrigins.Create(Name);
end;

destructor TPartText.Destroy;
begin
  Origins.Free;
  inherited Destroy;
end;

procedure TPartText.Add(const Piece: string);
begin
  Text := Text + Piece;
end;

function TPartText.Mark(Kind: TOdtOriginKind; Node: TXmlNode): TOdtOrigin;
begin
  Result := Origins.Add(Kind, Length(Text) + 1, Node);
end;

function TPartText.Relate(const Kind, Target: string; External: Boolean): string;
begin
  Inc(Links);
  Result := 'rId' + IntToStr(100 + Links);
  Relations := Relations + '<Relationship Id="' + Result + '" Type="' + RelationBase + Kind +
    '" Target="' + EscapeAttribute(Target) + '"' + IfThen(External, ' TargetMode="External"') +
    '/>';
end;

{ Numbers and pages }

function WordNumberFormat(const Format: string): string;
var
  I: Integer;
begin
  for I := 0 to High(NumberFormats) do
    if NumberFormats[I, 0] = Format then
      Exit(NumberFormats[I, 1]);
  Result := 'decimal';
end;

function OdtNumberFormat(const Format: string): string;
var
  I: Integer;
begin
  for I := 0 to High(NumberFormats) do
    if NumberFormats[I, 1] = Format then
      Exit(NumberFormats[I, 0]);
  Result := '1';
end;

function FirstMasterOf(Source: TOdtFile): string;
var
  I: Integer;
begin
  Result := 'Standard';
  if Source.FindNode('style:master-page', Result, opStyles) <> nil then Exit;
  for I := 0 to Source.Styles.Count - 1 do
    if TOdtStyle(Source.Styles[I]).Family = 'style:master-page' then
      Exit(TOdtStyle(Source.Styles[I]).Name);
end;

function MasterOf(Source: TOdtFile; Style: TOdtStyle): string;
var
  Depth: Integer;
begin
  Result := '';
  Depth := 0;
  while (Style <> nil) and (Depth < 40) do
  begin
    if Style.Node.Has('style:master-page-name') then
      Exit(Style.Node.Attribute('style:master-page-name'));
    if Style.Parent = '' then Exit;
    Style := Source.FindCommon(Style.Family, Style.Parent);
    Inc(Depth);
  end;
end;

function PageOf(Layout: TXmlNode): TOdtPage;
var
  Page, Columns: TXmlNode;

  function Margin(const Side: string): Integer;
  begin
    if Page = nil then
      Exit(1440);
    Result := TwipsOf(Page.Attribute('fo:margin-' + Side),
      TwipsOf(Page.Attribute('fo:margin'), 1440));
  end;

  function Band(const Name, Side: string): TOdtBand;
  var
    Node: TXmlNode;
  begin
    Result := Default(TOdtBand);
    Node := ChildElement(ChildElement(Layout, Name), 'style:header-footer-properties');
    if Node = nil then Exit;
    Result.IsGiven := True;
    Result.HeightName := 'svg:height';
    if not Node.Has('svg:height') and Node.Has('fo:min-height') then
      Result.HeightName := 'fo:min-height';
    Result.Height := TwipsOf(Node.Attribute(Result.HeightName));
    Result.Spacing := TwipsOf(Node.Attribute('fo:margin-' + Side));
  end;

begin
  Result := Default(TOdtPage);
  Page := ChildElement(Layout, 'style:page-layout-properties');
  Result.Width := 11906;
  Result.Height := 16838;
  if Page <> nil then
  begin
    Result.Width := TwipsOf(Page.Attribute('fo:page-width'), Result.Width);
    Result.Height := TwipsOf(Page.Attribute('fo:page-height'), Result.Height);
    Result.Landscape := Page.Attribute('style:print-orientation') = 'landscape';
    Result.Format := Page.Attribute('style:num-format');
    if (Page.Attribute('style:layout-grid-mode') = 'line') or
      (Page.Attribute('style:layout-grid-mode') = 'both') then
      Result.Grid := Max(0, TwipsOf(Page.Attribute('style:layout-grid-base-height')) +
        TwipsOf(Page.Attribute('style:layout-grid-ruby-height')));
  end;
  Result.Head := Band('style:header-style', 'bottom');
  Result.Foot := Band('style:footer-style', 'top');
  Result.Header := Margin('top');
  Result.Footer := Margin('bottom');
  Result.Top := Result.Header + Result.Head.Height + Result.Head.Spacing;
  Result.Bottom := Result.Footer + Result.Foot.Height + Result.Foot.Spacing;
  Result.Left := Margin('left');
  Result.Right := Margin('right');
  Columns := ChildElement(Page, 'style:columns');
  Result.Columns := 1;
  if Columns <> nil then
  begin
    Result.Columns := EnsureRange(StrToIntDef(Columns.Attribute('fo:column-count'), 1), 1, 40);
    Result.Gap := TwipsOf(Columns.Attribute('fo:column-gap'));
  end;
end;

{ TOdtReader }

constructor TOdtReader.Create(ABridge: TOdtBridge);

  function NewList(const Separator: Char = #9): TStringList;
  begin
    Result := TStringList.Create;
    Result.CaseSensitive := True;
    Result.NameValueSeparator := Separator;
  end;

begin
  inherited Create;
  FBridge := ABridge;
  FSource := ABridge.Source;
  FParts := TObjectList.Create(True);
  FMedia := NewList;
  FRunCache := NewList;
  FListStyles := NewList;
  FHeaders := NewList;
  FLastNumbers := NewList;
  FListIds := NewList;
  FBreakSections := NewList;
  FGiven := NewList;
  FBreaks := TList.Create;
end;

destructor TOdtReader.Destroy;
begin
  FParts.Free;
  FMedia.Free;
  FRunCache.Free;
  FListStyles.Free;
  FHeaders.Free;
  FLastNumbers.Free;
  FListIds.Free;
  FBreakSections.Free;
  FGiven.Free;
  FBreaks.Free;
  inherited Destroy;
end;

procedure TOdtReader.AddEntry(const Name, Text, ContentType: string);
begin
  SetLength(FEntries, Length(FEntries) + 1);
  FEntries[High(FEntries)] := NamedBytes(Name, Text);
  if ContentType <> '' then
    FTypes := FTypes + '<Override PartName="/' + Name + '" ContentType="' + ContentType + '"/>';
end;

function TOdtReader.Track(Kind: TOdtOriginKind; Node: TXmlNode): TOdtOrigin;
begin
  Result := nil;
  if FSilent > 0 then Exit;
  Result := FOut.Mark(Kind, Node);
  Result.Part := FPart;
end;

function Joined(const Path: TXmlNodes; Node: TXmlNode): TXmlNodes;
begin
  Result := Copy(Path);
  AddNode(Result, Node);
end;

function IsOdtContainer(Node: TXmlNode): Boolean;
var
  Name: string;
begin
  for Name in Containers do
    if Node.Name = Name then
      Exit(True);
  Result := False;
end;

{ Styles }

{ The attributes that belong to the font sizes are parts of others in styles. }
procedure TakeSizes(Own, Full: TOdtProps);
const
  Names: array[0..2] of string = ('fo:font-size', 'style:font-size-asian',
    'style:font-size-complex');
var
  Name: string;
  Part: Double;
begin
  for Name in Names do
    if PartOf(Own[Name], Part) then
      Own.Put(Name, Full[Name]);
end;

function BorderXml(const Name, Value: string): string;
var
  Part, Color, Kind: string;
  Width, Read: Double;
begin
  Result := '';
  if Value = '' then Exit;
  Color := 'auto';
  Kind := '';
  Width := 15;
  for Part in Value.Split([' ']) do
    if ColorOf(Part) <> '' then
      Color := ColorOf(Part)
    else if ReadLength(Part, Read) then
      Width := Read
    else if Part = 'thin' then
      Width := 10
    else if Part <> '' then
      Kind := Part;
  if (Kind = 'none') or (Kind = 'hidden') or (Kind = '') or (Width <= 0) then
    Exit('<w:' + Name + ' w:val="nil"/>');
  if (Kind = 'double') or (Kind = 'dashed') or (Kind = 'dotted') then
  else
    Kind := 'single';
  if Kind = 'double' then
    Width := Width / 3;
  Result := '<w:' + Name + ' w:val="' + Kind + '" w:sz="' +
    IntToStr(EnsureRange(Round(Width * 8 / 20), 2, 96)) + '" w:space="0" w:color="' + Color +
    '"/>';
end;

function BordersXml(Props: TOdtProps): string;
const
  Sides: array[0..3] of string = ('top', 'left', 'bottom', 'right');
var
  Side: string;
begin
  Result := '';
  for Side in Sides do
    if Props.Has('fo:border-' + Side) then
      Result := Result + BorderXml(Side, Props['fo:border-' + Side])
    else
      Result := Result + BorderXml(Side, Props['fo:border']);
end;

{ The w:pPr without its ends. Numbers is the w:numPr. }
function ParaXml(Props: TOdtProps; Left: Integer; Numbers: string): string;
const
  Behind: array[0..7] of string = ('<w:shd', '<w:tabs', '<w:bidi', '<w:snapToGrid',
    '<w:spacing', '<w:ind', '<w:contextualSpacing', '<w:jc');
var
  Name, Borders: string;
  At: Integer;
begin
  Result := WordParaXml(Props, Left);
  Borders := BordersXml(Props);
  if Borders <> '' then
    Numbers := Numbers + '<w:pBdr>' + Borders + '</w:pBdr>';
  if Numbers = '' then Exit;
  At := Length(Result) + 1;
  for Name in Behind do
    if Pos(Name, Result) > 0 then
      At := Min(At, Pos(Name, Result));
  Insert(Numbers, Result, At);
end;

function TOdtReader.StyleId(Style: TOdtStyle): string;
var
  I: Integer;
begin
  if (Style <> nil) and Style.IsAuto then
    Style := FSource.FindCommon('paragraph', Style.Parent);
  Result := '';
  if Style = nil then Exit;
  for I := 0 to FBridge.Styles.Count - 1 do
    if FBridge.Styles.ValueFromIndex[I] = Style.Name then
      Exit(FBridge.Styles.Names[I]);
end;

procedure TOdtReader.ReadStyles;
const
  Known: array[0..4] of string = ('Title', 'Subtitle', 'Quote', 'Caption', 'List Paragraph');
var
  I, J: Integer;
  Style: TOdtStyle;
  Own, Full: TOdtProps;
  Shown, Id, Text, Para, Letters, Next: string;
  Level: Integer;
  Names: TStringList;

  procedure Props(WithParents: Boolean);
  begin
    Own.Free;
    Full.Free;
    Own := TOdtProps.Create;
    Full := TOdtProps.Create;
    FSource.Collect(Style, TextProps, Own, False, not WithParents);
    FSource.Collect(Style, TextProps, Full);
    TakeSizes(Own, Full);
    Letters := WordRunXml(Own, FSource, opStyles);
    Own.Free;
    Own := TOdtProps.Create;
    FSource.Collect(Style, ParaProps, Own, False, not WithParents);
    { Every paragraph has all of its tabs, since Word adds those of a style to them. }
    Own.Tabs := nil;
  end;

begin
  Own := nil;
  Full := nil;
  Names := TStringList.Create;
  try
    { What nothing says anything about }
    Style := nil;
    Props(False);
    if not Full.Has('fo:font-size') and not Full.Has('style:font-size-asian') then
      Letters := Letters + '<w:sz w:val="24"/>';
    if not Own.Has('fo:widows') and not Own.Has('fo:orphans') then
      Own.Put('fo:widows', '0');
    FStyleText := '<w:docDefaults><w:rPrDefault><w:rPr>' + Letters +
      '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>' + ParaXml(Own, 0, '') +
      '</w:pPr></w:pPrDefault></w:docDefaults>';
    for I := 0 to FSource.Styles.Count - 1 do
    begin
      Style := TOdtStyle(FSource.Styles[I]);
      if Style.IsAuto or (Style.Family <> 'paragraph') then Continue;
      Shown := Style.Node.Attribute('style:display-name', Style.Name);
      Id := '';
      if Style.Name = 'Standard' then
        Id := 'Normal'
      else if (Copy(Shown, 1, 8) = 'Heading ') and (Length(Shown) = 9) and
        (Shown[9] in ['1'..'9']) then
        Id := 'Heading' + Shown[9]
      else
        for Text in Known do
          if Shown = Text then
            Id := StringReplace(Text, ' ', '', []);
      if (Id = '') or (FBridge.Styles.IndexOfName(Id) >= 0) then
        Id := 'Odt' + IntToStr(I);
      FBridge.Styles.Add(Id + #9 + Style.Name);
    end;
    if FBridge.Styles.IndexOfName('Normal') < 0 then
      FStyleText := FStyleText + '<w:style w:type="paragraph" w:default="1" ' +
        'w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
    for I := 0 to FBridge.Styles.Count - 1 do
    begin
      Id := FBridge.Styles.Names[I];
      Style := FSource.FindCommon('paragraph', FBridge.Styles.ValueFromIndex[I]);
      Props(True);
      Shown := Style.Node.Attribute('style:display-name', Style.Name);
      Level := StrToIntDef(Style.Node.Attribute('style:default-outline-level'), 0);
      if Id = 'Normal' then
        Shown := 'Normal'
      else if Copy(Id, 1, 7) = 'Heading' then
      begin
        Shown := LowerCase(Shown);
        if Level = 0 then
          Level := StrToInt(Id[8]);
      end;
      while Names.IndexOf(Shown) >= 0 do
        Shown := Shown + ' ';
      Names.Add(Shown);
      Para := ParaXml(Own, 0, '');
      if InRange(Level, 1, 9) then
        Para := Para + '<w:outlineLvl w:val="' + IntToStr(Level - 1) + '"/>';
      Text := '<w:style w:type="paragraph"' + IfThen(Id = 'Normal', ' w:default="1"') +
        ' w:styleId="' + Id + '"><w:name w:val="' + EscapeAttribute(Shown) + '"/>';
      Next := '';
      if Style.Parent <> '' then
        Next := StyleId(FSource.FindCommon('paragraph', Style.Parent));
      if (Next <> '') and (Next <> Id) then
        Text := Text + '<w:basedOn w:val="' + Next + '"/>';
      Next := Style.Node.Attribute('style:next-style-name');
      if Next <> '' then
        Next := StyleId(FSource.FindCommon('paragraph', Next));
      if Next <> '' then
        Text := Text + '<w:next w:val="' + Next + '"/>';
      FStyleText := FStyleText + Text + '<w:qFormat/><w:pPr>' + Para + '</w:pPr><w:rPr>' +
        Letters + '</w:rPr></w:style>';
    end;
    J := Pos('<w:style w:type="table"', BlankPart('word/styles.xml'));
    Text := Copy(BlankPart('word/styles.xml'), J, MaxInt);
    FStyleText := FStyleText + Copy(Text, 1, Pos('</w:style>', Text) + 9);
  finally
    Own.Free;
    Full.Free;
    Names.Free;
  end;
end;

{ The w:rPr of the letters inside of the spans that are open }
function TOdtReader.RunXml: string;
var
  Own, Full: TOdtProps;
  Key, Name: string;
  Node: TXmlNode;
  Style: TOdtStyle;
  I: Integer;
begin
  Key := IntToStr(Ord(FPart));
  if FParaStyle <> nil then
    Key := Key + '/' + FParaStyle.Name;
  for Node in FChain do
    Key := Key + '/' + Node.Attribute('text:style-name');
  I := FRunCache.IndexOfName(Key);
  if I >= 0 then
    Exit(FRunCache.ValueFromIndex[I]);
  Own := TOdtProps.Create;
  Full := TOdtProps.Create;
  try
    if FParaStyle <> nil then
    begin
      FSource.Collect(FParaStyle, TextProps, Full);
      if FParaStyle.IsAuto then
        Own.Take(FParaStyle.Node.Child(TextProps));
    end
    else
      FSource.Collect(nil, TextProps, Full);
    for Node in FChain do
    begin
      Name := Node.Attribute('text:style-name');
      if Name = '' then Continue;
      Style := FSource.Find('text', Name, FPart);
      if Style = nil then Continue;
      FSource.Collect(Style, TextProps, Full, True, False);
      FSource.Collect(Style, TextProps, Own, True, False);
      TakeSizes(Own, Full);
    end;
    TakeSizes(Own, Full);
    Result := WordRunXml(Own, FSource, FPart);
  finally
    Own.Free;
    Full.Free;
  end;
  if Result <> '' then
    Result := '<w:rPr>' + Result + '</w:rPr>';
  FRunCache.Add(Key + #9 + Result);
end;

{ Lists }

function TOdtReader.LevelXml(Level: TXmlNode; Depth: Integer): string;
var
  Place, Label_: TXmlNode;
  Left, Hanging, Shown, I: Integer;
  Suffix, Text, Format, Letters, Start: string;
  Props: TOdtProps;
begin
  Left := 400 * (Depth + 1);
  Hanging := 360;
  Suffix := '';
  Text := '%' + IntToStr(Depth + 1) + '.';
  Format := 'decimal';
  Letters := '';
  Start := '1';
  if Level <> nil then
  begin
    Place := Level.Child('style:list-level-properties');
    Label_ := ChildElement(Place, 'style:list-level-label-alignment');
    if (Label_ <> nil) and
      (Place.Attribute('text:list-level-position-and-space-mode') = 'label-alignment') then
    begin
      Left := TwipsOf(Label_.Attribute('fo:margin-left'), Left);
      Hanging := Max(0, -TwipsOf(Label_.Attribute('fo:text-indent')));
      if Label_.Attribute('text:label-followed-by') = 'space' then
        Suffix := '<w:suff w:val="space"/>'
      else if Label_.Attribute('text:label-followed-by') = 'nothing' then
        Suffix := '<w:suff w:val="nothing"/>';
    end
    else
    begin
      Hanging := 0;
      Left := 0;
      if Place <> nil then
      begin
        Hanging := TwipsOf(Place.Attribute('text:min-label-width'));
        Left := TwipsOf(Place.Attribute('text:space-before')) + Hanging;
      end;
    end;
    Props := TOdtProps.Create;
    try
      Props.Take(Level.Child(TextProps));
      Letters := WordRunXml(Props, FSource, opContent);
    finally
      Props.Free;
    end;
    if Level.Name = 'text:list-level-style-number' then
    begin
      Format := WordNumberFormat(Level.Attribute('style:num-format'));
      Shown := EnsureRange(StrToIntDef(Level.Attribute('text:display-levels'), 1), 1, Depth + 1);
      Text := '';
      for I := Depth + 2 - Shown to Depth + 1 do
        Text := Text + IfThen(Text <> '', '.') + '%' + IntToStr(I);
      if Format = 'none' then
        Text := '';
      Text := Level.Attribute('style:num-prefix') + Text + Level.Attribute('style:num-suffix');
      Start := IntToStr(Max(0, StrToIntDef(Level.Attribute('text:start-value'), 1)));
    end
    else
    begin
      Format := 'bullet';
      Text := Level.Attribute('text:bullet-char', '•');
    end;
  end;
  Result := '<w:lvl w:ilvl="' + IntToStr(Depth) + '"><w:start w:val="' + Start +
    '"/><w:numFmt w:val="' + Format + '"/>' + Suffix + '<w:lvlText w:val="' +
    EscapeAttribute(Text) + '"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="' +
    IntToStr(Left) + '" w:hanging="' + IntToStr(Hanging) + '"/></w:pPr>' +
    IfThen(Letters <> '', '<w:rPr>' + Letters + '</w:rPr>') + '</w:lvl>';
end;

function TOdtReader.OpenList(Node: TXmlNode; const State: TListState): TListState;
var
  Name, Abstract, Number, Levels, Over: string;
  Style, Item: TXmlNode;
  ByDepth: array[0..8] of TXmlNode;
  I: Integer;
begin
  Result := State;
  Result.Level := Min(8, State.Level + 1);
  Name := Node.Attribute('text:style-name', State.Style);
  if (State.Level >= 0) and (Name = State.Style) then Exit;
  Result.Style := Name;
  Abstract := FListStyles.Values[Name + ' '];
  Over := '';
  if Abstract = '' then
  begin
    for I := 0 to 8 do
      ByDepth[I] := nil;
    Style := FSource.FindNode('text:list-style', Name, FPart);
    if Style <> nil then
      for Item in Style.Items do
        if Pos('text:list-level-style-', Item.Name) = 1 then
        begin
          I := StrToIntDef(Item.Attribute('text:level'), 0) - 1;
          if InRange(I, 0, 8) then
            ByDepth[I] := Item;
        end;
    Levels := '';
    for I := 0 to 8 do
      Levels := Levels + LevelXml(ByDepth[I], I);
    Abstract := IntToStr(FListStyles.Count + 1);
    FListStyles.Add(Name + ' '#9 + Abstract);
    FAbstracts := FAbstracts + '<w:abstractNum w:abstractNumId="' + Abstract +
      '"><w:multiLevelType w:val="multilevel"/>' + Levels + '</w:abstractNum>';
  end
  else
    { Word counts on in every list with the same looks. }
    for I := 0 to 8 do
      Over := Over + '<w:lvlOverride w:ilvl="' + IntToStr(I) + '"><w:startOverride w:val="1"/>' +
        '</w:lvlOverride>';
  Number := '';
  if Node.Has('text:continue-list') then
    Number := FListIds.Values[Node.Attribute('text:continue-list') + ' '];
  if (Number = '') and (Node.Attribute('text:continue-numbering') = 'true') then
    Number := FLastNumbers.Values[Name + ' '];
  if Number = '' then
  begin
    Number := IntToStr(FBridge.Lists.Count + 1);
    FBridge.Lists.AddObject(Number + #9 + Name, Node);
    FNumbers := FNumbers + '<w:num w:numId="' + Number + '"><w:abstractNumId w:val="' +
      Abstract + '"/>' + Over + '</w:num>';
  end;
  if Node.Has('xml:id') then
    FListIds.Add(Node.Attribute('xml:id') + ' '#9 + Number);
  FLastNumbers.Values[Name + ' '] := Number;
  Result.NumId := Number;
end;

{ Blocks }

function HasTable(Node: TXmlNode): Boolean;
var
  Item: TXmlNode;
begin
  Result := False;
  for Item in Node.Items do
    if (Node.Name = 'draw:text-box') and (Item.Name = 'table:table') then
      Exit(True)
    else if (Item.Name = 'draw:frame') or (Item.Name = 'draw:text-box') or
      (Item.Name = 'text:span') then
      if HasTable(Item) then
        Exit(True);
end;

{ Whether a paragraph shows something that is no frame with a table. With UpToTable only what is
  before the first of them counts. }
function ShowsMore(Node: TXmlNode; UpToTable: Boolean = False): Boolean;
var
  Found: Boolean;

  function Look(Node: TXmlNode): Boolean;
  var
    Item: TXmlNode;
  begin
    Result := False;
    for Item in Node.Items do
    begin
      if Item.Kind = xnText then
        Result := Trim(Item.Raw) <> ''
      else if Item.Kind <> xnElement then
        Continue
      else if Item.Name = 'text:span' then
        Result := Look(Item)
      else if (Pos('draw:', Item.Name) = 1) and HasTable(Item) then
        Found := UpToTable
      else
        Result := (Pos('text:bookmark', Item.Name) <> 1) and
          (Item.Name <> 'text:soft-page-break') and (Item.Name <> 'text:s');
      if Result or Found then Exit;
    end;
  end;

begin
  Found := False;
  Result := Look(Node);
end;

procedure TOdtReader.Flow(Node: TXmlNode; const Path: TXmlNodes; var State: TListState);
var
  Item: TXmlNode;
  Inner: TListState;
begin
  for Item in Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    if (Item.Name = 'text:p') or (Item.Name = 'text:h') then
      Paragraph(Item, Joined(Path, Item), State)
    else if Item.Name = 'table:table' then
    begin
      Table(Item, Joined(Path, Item), '');
      { Only a paragraph can end a section. }
      if (FSilent = 0) and (FBreaks.IndexOf(Item) >= 0) then
        EndSection(FBreaks.IndexOf(Item));
    end
    else if Item.Name = 'text:list' then
    begin
      Inner := OpenList(Item, State);
      Flow(Item, Joined(Path, Item), Inner);
    end
    else if IsOdtContainer(Item) then
    begin
      Inner := State;
      if Item.Name = 'text:list-item' then
        Inner.IsNew := True
      else if Item.Name = 'text:list-header' then
        Inner.IsNew := False
      else
        Inner.Level := -1;
      Flow(Item, Joined(Path, Item), Inner);
    end;
  end;
end;

procedure TOdtReader.FramedTables(Node: TXmlNode; const Path: TXmlNodes; var State: TListState);
var
  Item: TXmlNode;
  Props: TOdtProps;
  Align: string;
begin
  for Item in Node.Items do
    if (Node.Name = 'draw:text-box') and (Item.Name = 'table:table') then
    begin
      Align := '';
      if Path[High(Path) - 1].Attribute('text:anchor-type') = 'as-char' then
      begin
        Props := TOdtProps.Create;
        try
          FSource.Collect(FParaStyle, ParaProps, Props);
          Align := OdtParaKeys(Props).Align;
        finally
          Props.Free;
        end;
      end;
      Table(Item, Joined(Path, Item), Align);
    end
    else if (Item.Name = 'draw:frame') or (Item.Name = 'draw:text-box') or
      (Item.Name = 'text:span') then
      FramedTables(Item, Joined(Path, Item), State);
end;

procedure TOdtReader.Paragraph(Node: TXmlNode; const Path: TXmlNodes; var State: TListState);
var
  Origin: TOdtOrigin;
  Own, Full: TOdtProps;
  Name, Id, Numbers, Text: string;
  Left, Level, Index: Integer;
  Style, Before: TOdtStyle;
  OldChain: TXmlNodes;
  IsFramed, IsFirst: Boolean;
begin
  Name := Node.Attribute('text:style-name');
  Style := FSource.Find('paragraph', Name, FPart);
  Before := FParaStyle;
  OldChain := FChain;
  FParaStyle := Style;
  FChain := nil;
  Own := TOdtProps.Create;
  Full := TOdtProps.Create;
  try
    Index := FBreaks.IndexOf(Node);
    IsFramed := (FSilent = 0) and HasTable(Node);
    if IsFramed and not ShowsMore(Node) then
    begin
      FramedTables(Node, Path, State);
      if Index >= 0 then
        EndSection(Index);
      Exit;
    end;
    if (Style <> nil) and Style.IsAuto then
      Own.Take(Style.Node.Child(ParaProps));
    { The table comes before the text, unless some text is before it. }
    IsFirst := IsFramed and not ShowsMore(Node, True);
    if IsFirst then
      FramedTables(Node, Path, State);
    FSource.Collect(Style, ParaProps, Full);
    Left := OdtParaKeys(Full).Left;
    Own.Tabs := Full.Tabs;
    Id := StyleId(Style);
    Numbers := '';
    Origin := Track(ooPara, Node);
    if Origin <> nil then
      Origin.Path := Path;
    if State.Level >= 0 then
      if State.IsNew then
      begin
        Numbers := '<w:numPr><w:ilvl w:val="' + IntToStr(State.Level) + '"/><w:numId w:val="' +
          State.NumId + '"/></w:numPr>';
      end;
    if (Origin <> nil) and (State.Level >= 0) then
    begin
      Origin.NumId := State.NumId;
      Origin.Level := State.Level;
      Origin.IsMore := not State.IsNew;
    end;
    State.IsNew := False;
    Text := '';
    if Id <> '' then
      Text := '<w:pStyle w:val="' + Id + '"/>';
    Text := Text + ParaXml(Own, Left, Numbers);
    if Node.Name = 'text:h' then
    begin
      Level := StrToIntDef(Node.Attribute('text:outline-level'), 1);
      Text := Text + '<w:outlineLvl w:val="' + IntToStr(EnsureRange(Level, 1, 9) - 1) + '"/>';
    end;
    FOut.Add('<w:p><w:pPr>' + Text + RunXml);
    if Index >= 0 then
      AddSection(Index);
    FOut.Add('</w:pPr>');
    FLastSpace := True;
    Inside(Node);
    if Full['fo:break-after'] = 'page' then
    begin
      Track(ooRun, nil);
      FOut.Add('<w:r><w:br w:type="page"/></w:r>');
    end;
    FOut.Add('</w:p>');
    if IsFramed and not IsFirst then
      FramedTables(Node, Path, State);
  finally
    Own.Free;
    Full.Free;
    FParaStyle := Before;
    FChain := OldChain;
  end;
end;

{ The inside of a paragraph }

procedure TOdtReader.Run(Kind: TOdtOriginKind; Node: TXmlNode; const Item, Text: string);
var
  Origin: TOdtOrigin;
  Look: string;
begin
  Origin := Track(Kind, Node);
  if Origin <> nil then
  begin
    Origin.Path := Copy(FChain);
    Origin.Text := Text;
  end;
  Look := RunXml;
  if Kind = ooNote then
  begin
    Look := StringReplace(Look, '</w:rPr>', '', []);
    if Look = '' then
      Look := '<w:rPr>';
    Look := Look + '<w:vertAlign w:val="superscript"/></w:rPr>';
  end;
  FOut.Add('<w:r>' + Look + Item + '</w:r>');
end;

procedure TOdtReader.Letters(const Text: string);
var
  Shown: string;
  I: Integer;
begin
  { Space in a row is one space, and none at the start. }
  Shown := '';
  for I := 1 to Length(Text) do
    if Text[I] in [' ', #9, #10, #13] then
    begin
      if not FLastSpace then
        Shown := Shown + ' ';
      FLastSpace := True;
    end
    else
    begin
      Shown := Shown + Text[I];
      FLastSpace := False;
    end;
  if Shown <> '' then
    Run(ooRun, nil, '<w:t xml:space="preserve">' + EscapeAttribute(Shown) + '</w:t>');
end;

procedure TOdtReader.Keep(Node: TXmlNode);
var
  Origin: TOdtOrigin;
begin
  if FSilent > 0 then Exit;
  Inc(FBookmarks);
  Origin := Track(ooKeep, Node);
  Origin.Path := Copy(FChain);
  FOut.Add('<w:bookmarkStart w:id="' + IntToStr(FBookmarks) + '" w:name="_odt' +
    IntToStr(FBookmarks) + '"/><w:bookmarkEnd w:id="' + IntToStr(FBookmarks) + '"/>');
end;

{ The text that an element shows }
function ShownText(Node: TXmlNode): string;
var
  Item: TXmlNode;
begin
  Result := '';
  for Item in Node.Items do
    if Item.Kind = xnText then
      Result := Result + DecodeXmlText(Item.Raw)
    else if Item.Name = 'text:s' then
      Result := Result + StringOfChar(' ', EnsureRange(StrToIntDef(Item.Attribute('text:c'), 1),
        1, 10000))
    else if (Item.Kind = xnElement) and (Item.Name <> 'text:ruby-text') and
      (Pos('office:', Item.Name) <> 1) and (Pos('draw:', Item.Name) <> 1) and
      (Item.Name <> 'text:note') then
      Result := Result + ShownText(Item);
end;

procedure TOdtReader.Inside(Node: TXmlNode);
var
  Item: TXmlNode;
  Before: TXmlNodes;
  Text, Link: string;
begin
  for Item in Node.Items do
    if Item.Kind = xnText then
      Letters(DecodeXmlText(Item.Raw))
    else if Item.Kind = xnElement then
      if (Item.Name = 'text:span') or (Item.Name = 'text:a') or (Item.Name = 'text:meta') then
      begin
        Before := FChain;
        FChain := Joined(FChain, Item);
        Link := '';
        if Item.Name = 'text:a' then
        begin
          Link := Item.Attribute('xlink:href');
          if Copy(Link, 1, 1) = '#' then
            Link := '<w:hyperlink w:anchor="' + EscapeAttribute(Copy(Link, 2, MaxInt)) + '">'
          else if Link <> '' then
            Link := '<w:hyperlink r:id="' + FOut.Relate('hyperlink', Link, True) + '">';
          FOut.Add(Link);
        end;
        Inside(Item);
        if Link <> '' then
          FOut.Add('</w:hyperlink>');
        FChain := Before;
      end
      else if Item.Name = 'text:s' then
      begin
        Run(ooRun, nil, '<w:t xml:space="preserve">' + StringOfChar(' ',
          EnsureRange(StrToIntDef(Item.Attribute('text:c'), 1), 1, 10000)) + '</w:t>');
        FLastSpace := False;
      end
      else if Item.Name = 'text:tab' then
      begin
        Run(ooRun, nil, '<w:tab/>');
        FLastSpace := False;
      end
      else if Item.Name = 'text:line-break' then
      begin
        Run(ooRun, nil, '<w:br/>');
        FLastSpace := False;
      end
      else if Item.Name = 'text:note' then
        Note(Item)
      else if (Item.Name = 'text:page-number') or (Item.Name = 'text:page-count') then
      begin
        Track(ooField, Item);
        FOut.Add('<w:fldSimple w:instr=" ' + IfThen(Item.Name = 'text:page-number', 'PAGE',
          'NUMPAGES') + ' "><w:r>' + RunXml + '<w:t>1</w:t></w:r></w:fldSimple>');
        FLastSpace := False;
      end
      else if (Pos('draw:', Item.Name) = 1) or (Item.Name = 'dr3d:scene') then
      begin
        if HasTable(Item) and (FSilent = 0) or (Item.Name = 'draw:a') then
          Keep(Item)
        else
          Drawing(Item);
        FLastSpace := False;
      end
      else
      begin
        Text := '';
        if (Pos('text:', Item.Name) = 1) and (Pos('-start', Item.Name) = 0) and
          (Pos('-end', Item.Name) = 0) and (Item.Name <> 'text:toc-mark') then
          Text := ShownText(Item);
        if Text = '' then
          Keep(Item)
        else
        begin
          Run(ooField, Item, '<w:t xml:space="preserve">' + EscapeAttribute(Text) + '</w:t>',
            Text);
          FLastSpace := False;
        end;
      end;
end;

procedure TOdtReader.Note(Node: TXmlNode);
var
  Before: TPartText;
  OldStyle: TOdtStyle;
  OldChain: TXmlNodes;
  Name, Id: string;
  State: TListState;
  At, Start, I: Integer;
  Mark: string;
  Body: TXmlNode;
begin
  Body := Node.Child('text:note-body');
  if (Body = nil) or (FSilent > 0) then
  begin
    Keep(Node);
    Exit;
  end;
  Inc(FNotes);
  Id := IntToStr(FNotes);
  Name := 'footnote';
  if Node.Attribute('text:note-class') = 'endnote' then
    Name := 'endnote';
  Run(ooNote, Node, '<w:' + Name + 'Reference w:id="' + Id + '"/>', Id);
  FLastSpace := False;
  Before := FOut;
  OldStyle := FParaStyle;
  OldChain := FChain;
  if Name = 'footnote' then
    FOut := FFootnotes
  else
    FOut := FEndnotes;
  FOut.Add('<w:' + Name + ' w:id="' + Id + '">');
  Start := Length(FOut.Text);
  At := FOut.Origins.Count;
  State := Default(TListState);
  State.Level := -1;
  Flow(Body, nil, State);
  { The sign of the note stands before its text. }
  I := Pos('<w:p>', FOut.Text, Start);
  if I = 0 then
    FOut.Add('<w:p/>')
  else
  begin
    Inc(I, 5);
    if Copy(FOut.Text, I, 7) = '<w:pPr>' then
      I := Pos('</w:pPr>', FOut.Text, I) + 8;
    Mark := '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:' + Name + 'Ref/></w:r>';
    Insert(Mark, FOut.Text, I);
    for At := At to FOut.Origins.Count - 1 do
      if FOut.Origins[At].Start >= I then
        Inc(FOut.Origins[At].Start, Length(Mark));
  end;
  FOut.Add('</w:' + Name + '>');
  FOut := Before;
  FParaStyle := OldStyle;
  FChain := OldChain;
  FLastSpace := False;
end;

{ Drawings }

function TOdtReader.MediaOf(const Href: string): string;
const
  Shown: array[0..4] of string = ('.png', '.jpg', '.jpeg', '.gif', '.bmp');
var
  Data: TBytes;
  Name, Extension, Part: string;
begin
  Name := Href;
  if Copy(Name, 1, 2) = './' then
    Delete(Name, 1, 2);
  Result := FMedia.Values[Name];
  if Result <> '' then Exit;
  Extension := '';
  for Part in Shown do
    if SameText(ExtractFileExt(Name), Part) then
      Extension := Part;
  Data := FSource.Read(Name);
  if (Data = nil) or (Length(Data) < 4) then Exit;
  if (Data[0] = $89) and (Data[1] = $50) then Extension := '.png'
  else if (Data[0] = $FF) and (Data[1] = $D8) then Extension := '.jpg';
  if Extension = '' then Exit;
  Result := 'media/image' + IntToStr(FMedia.Count + 1) + Extension;
  FMedia.Add(Name + #9 + Result);
  SetLength(FEntries, Length(FEntries) + 1);
  FEntries[High(FEntries)] := NamedBytes('word/' + Result, Data);
end;

function AlignName(const Text: string): string;
begin
  Result := '';
  if (Text = 'left') or (Text = 'center') or (Text = 'right') or (Text = 'top') or
    (Text = 'bottom') then
    Result := Text
  else if Text = 'middle' then
    Result := 'center';
end;

function EmuOf(Twips: Integer): string;
begin
  Result := IntToStr(Int64(Twips) * EmuPerTwip);
end;

{ The w:drawing inside of a run }
procedure TOdtReader.Drawing(Node: TXmlNode);
var
  Style: TOdtStyle;
  Props: TOdtProps;
  Width, Height, X, Y: Integer;
  Box: TXmlNode;
  Text, Inner, Wrap, Number, Rel: string;

  function Size(const Name, Least: string): Integer;
  begin
    Result := TwipsOf(Node.Attribute(Name));
    if Result = 0 then
      Result := TwipsOf(Node.Attribute(Least));
    if (Result = 0) and (Box <> nil) then
      Result := TwipsOf(Box.Attribute(Least));
    if Result = 0 then
      Result := TwipsOf(Props[Name], TwipsOf(Props[Least]));
  end;

  function Position(const Direction, Offset: string; Horizontal: Boolean): string;
  var
    Place, From: string;
  begin
    Rel := Props['style:' + Direction + '-rel'];
    if Pos('page-content', Rel) > 0 then From := 'margin'
    else if Pos('page', Rel) = 1 then From := 'page'
    else if (Rel = 'char') and Horizontal then From := 'character'
    else if Rel = 'line' then From := IfThen(Horizontal, 'column', 'line')
    else From := IfThen(Horizontal, 'column', 'paragraph');
    if (Rel = '') and (Node.Attribute('text:anchor-type') = 'page') then
      From := 'page';
    Place := AlignName(Props['style:' + Direction + '-pos']);
    if Place <> '' then
      Place := '<wp:align>' + Place + '</wp:align>'
    else
      Place := '<wp:posOffset>' + Offset + '</wp:posOffset>';
    Result := IfThen(Horizontal, 'H', 'V');
    Result := '<wp:position' + Result + ' relativeFrom="' + From + '">' + Place +
      '</wp:position' + Result + '>';
  end;

  function Distance(const Name, Side: string): string;
  begin
    Result := ' ' + Name + '="' + EmuOf(Max(0, TwipsOf(Props['fo:margin-' + Side],
      TwipsOf(Props['fo:margin'])))) + '"';
  end;

begin
  Props := TOdtProps.Create;
  try
    Style := FSource.Find('graphic', Node.Attribute('draw:style-name'), FPart);
    if Style = nil then
      Props.Take(ChildElement(FSource.DefaultStyle('graphic'), 'style:graphic-properties'))
    else
      FSource.Collect(Style, 'style:graphic-properties', Props);
    Box := Node.Child('draw:text-box');
    Width := Size('svg:width', 'fo:min-width');
    Height := Size('svg:height', 'fo:min-height');
    X := TwipsOf(Node.Attribute('svg:x'));
    Y := TwipsOf(Node.Attribute('svg:y'));
    if Node.Name = 'draw:line' then
    begin
      X := Min(TwipsOf(Node.Attribute('svg:x1')), TwipsOf(Node.Attribute('svg:x2')));
      Y := Min(TwipsOf(Node.Attribute('svg:y1')), TwipsOf(Node.Attribute('svg:y2')));
      Width := Abs(TwipsOf(Node.Attribute('svg:x1')) - TwipsOf(Node.Attribute('svg:x2')));
      Height := Abs(TwipsOf(Node.Attribute('svg:y1')) - TwipsOf(Node.Attribute('svg:y2')));
    end
    else
    begin
      if Width <= 0 then Width := 1134;
      if Height <= 0 then Height := 567;
    end;
    Inc(FDrawings);
    Number := IntToStr(FDrawings);
    if Style = nil then
      Inner := ShapeXml(Node, nil, Props, Width, Height)
    else
      Inner := ShapeXml(Node, Style.Node, Props, Width, Height);
    Inner := '<wp:docPr id="' + Number + '" name="' +
      EscapeAttribute(Node.Attribute('draw:name', 'Object ' + Number)) + '"/>' +
      '<a:graphic><a:graphicData uri="odt">' + Inner + '</a:graphicData></a:graphic>';
    Text := '<wp:extent cx="' + EmuOf(Width) + '" cy="' + EmuOf(Height) + '"/>';
    if Node.Attribute('text:anchor-type', 'paragraph') = 'as-char' then
      Text := '<wp:inline distT="0" distB="0" distL="0" distR="0">' + Text + Inner +
        '</wp:inline>'
    else
    begin
      Wrap := Props['style:wrap'];
      if Wrap = 'none' then
        Wrap := '<wp:wrapTopAndBottom/>'
      else if (Wrap = 'run-through') or (Wrap = '') then
        Wrap := '<wp:wrapNone/>'
      else
        Wrap := '<wp:wrapSquare wrapText="bothSides"/>';
      Text := '<wp:anchor' + Distance('distT', 'top') + Distance('distB', 'bottom') +
        Distance('distL', 'left') + Distance('distR', 'right') +
        ' simplePos="0" relativeHeight="' + IntToStr(StrToIntDef(
        Node.Attribute('draw:z-index'), 0) + 1) + '" behindDoc="' + IfThen((Wrap =
        '<wp:wrapNone/>') and (Props['style:run-through'] = 'background'), '1', '0') +
        '" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
        Position('horizontal', EmuOf(X), True) + Position('vertical', EmuOf(Y), False) + Text +
        Wrap + Inner + '</wp:anchor>';
    end;
    Run(ooDrawing, Node, '<w:drawing>' + Text + '</w:drawing>');
  finally
    Props.Free;
  end;
end;

function TOdtReader.ShapeXml(Node, Style: TXmlNode; Props: TOdtProps;
  Width, Height: Integer): string;
var
  Item, Box: TXmlNode;
  Media, Geometry, Fill, Line, Kind, Part, Pad, Anchor: string;
  State: TListState;
  Before: TPartText;
  OldStyle: TOdtStyle;
  OldChain: TXmlNodes;
  Value: Double;

  function Inset(const Side: string): string;
  begin
    Result := EmuOf(TwipsOf(Props['fo:padding-' + Side], TwipsOf(Props['fo:padding'])));
  end;

begin
  for Item in Node.Items do
    if (Item.Name = 'draw:image') and Item.Has('xlink:href') then
    begin
      Media := MediaOf(Item.Attribute('xlink:href'));
      if Media <> '' then
        Exit('<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name=""/><pic:cNvPicPr/></pic:nvPicPr>' +
          '<pic:blipFill><a:blip r:embed="' + FOut.Relate('image', Media) + '"/><a:stretch>' +
          '<a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/>' +
          '<a:ext cx="' + EmuOf(Width) + '" cy="' + EmuOf(Height) + '"/></a:xfrm>' +
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>');
    end;
  Box := Node.Child('draw:text-box');
  if (Node.Name = 'draw:frame') and (Box = nil) or (Node.Name = 'draw:g') or
    (Node.Name = 'dr3d:scene') or (Node.Name = 'draw:control') then
    Exit('<object/>');
  Geometry := 'rect';
  Kind := '';
  if Node.Child('draw:enhanced-geometry') <> nil then
    Kind := Node.Child('draw:enhanced-geometry').Attribute('draw:type');
  if (Node.Name = 'draw:ellipse') or (Node.Name = 'draw:circle') or (Kind = 'ellipse') then
    Geometry := 'ellipse'
  else if (Node.Name = 'draw:line') or (Node.Name = 'draw:connector') then
    Geometry := 'line'
  else if (Kind = 'round-rectangle') or (Kind = 'ooxml-roundRect') or
    (Node.Attribute('draw:corner-radius') <> '') then
    Geometry := 'roundRect'
  else if (Kind = 'isosceles-triangle') or (Kind = 'diamond') or (Kind = 'right-arrow') then
    Geometry := IfThen(Kind = 'diamond', Kind, IfThen(Kind = 'right-arrow', 'rightArrow',
      'triangle'));
  Fill := '<a:noFill/>';
  Line := '<a:ln><a:noFill/></a:ln>';
  if Node.Name = 'draw:frame' then
  begin
    if ColorOf(Props['fo:background-color']) <> '' then
      Fill := ColorOf(Props['fo:background-color'])
    else if (Props['draw:fill'] = 'solid') then
      Fill := ColorOf(Props['draw:fill-color']);
    for Part in (Props['fo:border'] + ' ' + Props['fo:border-top']).Split([' ']) do
      if ReadLength(Part, Value) and (Value > 0) then
        Line := EmuOf(Max(5, Round(Value)))
      else if (ColorOf(Part) <> '') and (Line[1] <> '<') then
        Line := '<a:ln w="' + Line + '"><a:solidFill><a:srgbClr val="' + ColorOf(Part) +
          '"/></a:solidFill></a:ln>';
    if Line[1] <> '<' then
      Line := '<a:ln><a:noFill/></a:ln>';
  end
  else
  begin
    if (Props['draw:fill'] = 'solid') or (Props['draw:fill'] = '') and
      (Props['draw:fill-color'] <> '') then
      Fill := ColorOf(Props['draw:fill-color']);
    if Props['draw:stroke'] <> 'none' then
    begin
      Part := ColorOf(Props['svg:stroke-color']);
      Line := '<a:ln w="' + EmuOf(Max(5, TwipsOf(Props['svg:stroke-width'], 10))) +
        '"><a:solidFill><a:srgbClr val="' + IfThen(Part = '', '000000', Part) +
        '"/></a:solidFill></a:ln>';
    end;
  end;
  if Fill = '' then
    Fill := '<a:noFill/>'
  else if Fill[1] <> '<' then
    Fill := '<a:solidFill><a:srgbClr val="' + Fill + '"/></a:solidFill>';
  Result := '<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' +
    EmuOf(Width) + '" cy="' + EmuOf(Height) + '"/></a:xfrm><a:prstGeom prst="' + Geometry +
    '"><a:avLst/></a:prstGeom>' + Fill + Line + '</wps:spPr>';
  if Box = nil then
    Box := Node;
  if (Box.Child('text:p') <> nil) or (Box.Child('text:h') <> nil) or
    (Box.Child('text:list') <> nil) or (Box.Child('table:table') <> nil) then
  begin
    { The text in a shape is shown, but cannot be changed. }
    Before := FOut;
    OldStyle := FParaStyle;
    OldChain := FChain;
    FOut := TPartText.Create('');
    Inc(FSilent);
    try
      FOut.Links := Before.Links;
      State := Default(TListState);
      State.Level := -1;
      Flow(Box, nil, State);
      Part := FOut.Text;
      Before.Relations := Before.Relations + FOut.Relations;
      Before.Links := FOut.Links;
    finally
      Dec(FSilent);
      FOut.Free;
      FOut := Before;
      FParaStyle := OldStyle;
      FChain := OldChain;
    end;
    if Copy(Part, Length(Part) - 7, 8) = '</w:tbl>' then
      Part := Part + '<w:p/>';
    Result := Result + '<wps:txbx><w:txbxContent>' + Part + '</w:txbxContent></wps:txbx>';
  end;
  Anchor := 't';
  if Props['draw:textarea-vertical-align'] = 'middle' then
    Anchor := 'ctr'
  else if Props['draw:textarea-vertical-align'] = 'bottom' then
    Anchor := 'b';
  Pad := ' lIns="' + Inset('left') + '" tIns="' + Inset('top') + '" rIns="' + Inset('right') +
    '" bIns="' + Inset('bottom') + '" anchor="' + Anchor + '"';
  Result := Result + '<wps:bodyPr' + Pad + '/></wps:wsp>';
end;

{ Tables }

type
  TGridCell = record
    Node: TXmlNode;
    { The column and row that it begins at, when it is a part of another one }
    Row, Col: Integer;
    ColSpan, RowSpan: Integer;
  end;

procedure TOdtReader.Table(Node: TXmlNode; const Path: TXmlNodes; const Align: string);
var
  { The columns: how wide, and which share of the table }
  Widths, Shares: array of Integer;
  Rows: array of record
    Node: TXmlNode;
    IsHeader: Boolean;
    Cells: array of TGridCell;
  end;
  ColCount: Integer;

  function RepeatOf(Item: TXmlNode; const Name: string; Limit: Integer): Integer;
  begin
    Result := EnsureRange(StrToIntDef(Item.Attribute(Name), 1), 1, Limit);
  end;

  procedure Gather(Group: TXmlNode; IsHeader: Boolean);
  var
    Item, Part: TXmlNode;
    Style: TOdtStyle;
    I, Wide, Share: Integer;
    Cell: TGridCell;
  begin
    for Item in Group.Items do
      if Item.Name = 'table:table-column' then
      begin
        Wide := 0;
        Share := 0;
        Style := FSource.Find('table-column', Item.Attribute('table:style-name'), FPart);
        if Style <> nil then
        begin
          Part := Style.Node.Child('style:table-column-properties');
          if Part <> nil then
          begin
            Wide := TwipsOf(Part.Attribute('style:column-width'));
            Share := StrToIntDef(Trim(StringReplace(
              Part.Attribute('style:rel-column-width'), '*', '', [])), 0);
          end;
        end;
        for I := 1 to RepeatOf(Item, 'table:number-columns-repeated', 200) do
        begin
          SetLength(Widths, Length(Widths) + 1);
          Widths[High(Widths)] := Wide;
          SetLength(Shares, Length(Widths));
          Shares[High(Shares)] := Share;
        end;
      end
      else if Item.Name = 'table:table-row' then
        for I := 1 to RepeatOf(Item, 'table:number-rows-repeated', 200) do
        begin
          SetLength(Rows, Length(Rows) + 1);
          Rows[High(Rows)].Node := Item;
          Rows[High(Rows)].IsHeader := IsHeader;
          for Part in Item.Items do
            if (Part.Name = 'table:table-cell') or (Part.Name = 'table:covered-table-cell') then
            begin
              Cell := Default(TGridCell);
              Cell.Node := Part;
              Cell.Row := High(Rows);
              Cell.ColSpan := RepeatOf(Part, 'table:number-columns-spanned', 200);
              Cell.RowSpan := RepeatOf(Part, 'table:number-rows-spanned', 10000);
              for Wide := 1 to RepeatOf(Part, 'table:number-columns-repeated', 200) do
                with Rows[High(Rows)] do
                begin
                  Cell.Col := Length(Cells);
                  SetLength(Cells, Length(Cells) + 1);
                  Cells[High(Cells)] := Cell;
                end;
            end;
          ColCount := Max(ColCount, Length(Rows[High(Rows)].Cells));
        end
      else if (Item.Name = 'table:table-header-rows') then
        Gather(Item, True)
      else if (Pos('table:table-row', Item.Name) = 1) or
        (Pos('table:table-column', Item.Name) = 1) or
        (Item.Name = 'table:table-header-columns') then
        Gather(Item, IsHeader);
  end;

  { Some programs (textutil of macOS is one) write columns that are together wider than the table.
    The table then keeps its own width, and the columns share it. }
  procedure FitWidths(Whole: Integer);
  var
    I: Integer;
    Sum: Int64;
    HasShares: Boolean;
  begin
    Sum := 0;
    for I := 0 to High(Widths) do
      Inc(Sum, Widths[I]);
    { A few twips more are only rounding. }
    if (Whole <= 0) or (Sum <= Whole + Whole div 50 + 20) then Exit;
    SetLength(Shares, Length(Widths));
    HasShares := True;
    for I := 0 to High(Shares) do
      HasShares := HasShares and (Shares[I] > 0);
    if not HasShares then
      Shares := Widths;
    Sum := 0;
    for I := 0 to High(Shares) do
      Inc(Sum, Shares[I]);
    for I := 0 to High(Widths) do
      Widths[I] := Max(1, Round(Int64(Whole) * Shares[I] / Sum));
  end;

  { Which cells are parts of which }
  procedure Cover;
  var
    R, C, I, J, ToRow, ToCol: Integer;
  begin
    for R := 0 to High(Rows) do
      for C := 0 to High(Rows[R].Cells) do
        with Rows[R].Cells[C] do
        begin
          if (Row <> R) or (Col <> C) or (Node = nil) or (Node.Name <> 'table:table-cell') then
            Continue;
          ToRow := Min(High(Rows), R + RowSpan - 1);
          ToCol := Min(ColCount - 1, C + ColSpan - 1);
          RowSpan := ToRow - R + 1;
          ColSpan := ToCol - C + 1;
          for I := R to ToRow do
            for J := C to ToCol do
              if J <= High(Rows[I].Cells) then
              begin
                Rows[I].Cells[J].Row := R;
                Rows[I].Cells[J].Col := C;
              end;
        end;
  end;

  function PropsOfCell(Cell: TXmlNode; const Merge: string; Wide, Span: Integer): string;
  const
    Sides: array[0..3] of string = ('top', 'left', 'bottom', 'right');
  var
    Props: TOdtProps;
    Style: TOdtStyle;
    Text, Side: string;
  begin
    Result := '<w:tcW w:w="' + IntToStr(Wide) + '" w:type="dxa"/>';
    if Span > 1 then
      Result := Result + '<w:gridSpan w:val="' + IntToStr(Span) + '"/>';
    Result := Result + Merge;
    if Cell = nil then Exit;
    Style := FSource.Find('table-cell', Cell.Attribute('table:style-name'), FPart);
    if Style = nil then Exit;
    Props := TOdtProps.Create;
    try
      FSource.Collect(Style, 'style:table-cell-properties', Props);
      Text := BordersXml(Props);
      if Text <> '' then
        Result := Result + '<w:tcBorders>' + Text + '</w:tcBorders>';
      if ColorOf(Props['fo:background-color']) <> '' then
        Result := Result + '<w:shd w:val="clear" w:color="auto" w:fill="' +
          ColorOf(Props['fo:background-color']) + '"/>';
      Text := '';
      for Side in Sides do
        Text := Text + '<w:' + Side + ' w:w="' + IntToStr(Max(0, TwipsOf(
          Props['fo:padding-' + Side], TwipsOf(Props['fo:padding'])))) + '" w:type="dxa"/>';
      Result := Result + '<w:tcMar>' + Text + '</w:tcMar>';
      if Props['style:vertical-align'] = 'middle' then
        Result := Result + '<w:vAlign w:val="center"/>'
      else if Props['style:vertical-align'] = 'bottom' then
        Result := Result + '<w:vAlign w:val="bottom"/>';
    finally
      Props.Free;
    end;
  end;

var
  Origin: TOdtOrigin;
  Props: TOdtProps;
  Style: TOdtStyle;
  I, R, C, Total, Wide, Unknown, Before: Integer;
  Text, Place: string;
  Cell, Top: TGridCell;
  State: TListState;
  IsRtl: Boolean;
begin
  ColCount := 0;
  Widths := nil;
  Shares := nil;
  Rows := nil;
  Gather(Node, False);
  if (Rows = nil) or (ColCount = 0) then Exit;
  Cover;
  SetLength(Widths, ColCount);
  Total := 0;
  Unknown := 0;
  for I := 0 to High(Widths) do
  begin
    Inc(Total, Widths[I]);
    if Widths[I] <= 0 then
      Inc(Unknown);
  end;
  Props := TOdtProps.Create;
  try
    Style := FSource.Find('table', Node.Attribute('table:style-name'), FPart);
    if Style <> nil then
      FSource.Collect(Style, 'style:table-properties', Props);
    if Unknown > 0 then
      for I := 0 to High(Widths) do
        if Widths[I] <= 0 then
          Widths[I] := Max(300, (TwipsOf(Props['style:width'], 9000) - Total) div Unknown);
    if Unknown = 0 then
      FitWidths(TwipsOf(Props['style:width']));
    Text := '<w:tblLayout w:type="fixed"/>';
    Place := Align;
    if (Place = '') and (Props['table:align'] <> 'margins') then
      Place := AlignName(Props['table:align']);
    if (Place = 'left') and (TwipsOf(Props['fo:margin-left']) <> 0) then
      Text := '<w:tblInd w:w="' + IntToStr(TwipsOf(Props['fo:margin-left'])) +
        '" w:type="dxa"/>' + Text
    else if (Place = 'center') or (Place = 'right') then
      Text := '<w:jc w:val="' + Place + '"/>' + Text;
    IsRtl := Pos('rl', Props['style:writing-mode']) = 1;
  finally
    Props.Free;
  end;
  Origin := Track(ooTable, Node);
  if Origin <> nil then
    Origin.Path := Path;
  Total := 0;
  for Wide in Widths do
    Inc(Total, Wide);
  FOut.Add('<w:tbl><w:tblPr>' + IfThen(IsRtl, '<w:bidiVisual/>') + '<w:tblW w:w="' + IntToStr(Total) + '" w:type="dxa"/>' + Text +
    '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>' +
    '</w:tblCellMar></w:tblPr><w:tblGrid>');
  for Wide in Widths do
    FOut.Add('<w:gridCol w:w="' + IntToStr(Wide) + '"/>');
  FOut.Add('</w:tblGrid>');
  for R := 0 to High(Rows) do
  begin
    Track(ooRow, Rows[R].Node);
    Text := '';
    Style := FSource.Find('table-row', Rows[R].Node.Attribute('table:style-name'), FPart);
    if Style <> nil then
    begin
      Props := TOdtProps.Create;
      try
        FSource.Collect(Style, 'style:table-row-properties', Props);
        if Props['fo:keep-together'] = 'always' then
          Text := Text + '<w:cantSplit/>';
        if TwipsOf(Props['style:row-height']) > 0 then
          Text := Text + '<w:trHeight w:val="' + IntToStr(TwipsOf(Props['style:row-height'])) +
            '" w:hRule="exact"/>'
        else if TwipsOf(Props['style:min-row-height']) > 0 then
          Text := Text + '<w:trHeight w:val="' +
            IntToStr(TwipsOf(Props['style:min-row-height'])) + '" w:hRule="atLeast"/>';
      finally
        Props.Free;
      end;
    end;
    if Rows[R].IsHeader then
      Text := Text + '<w:tblHeader/>';
    FOut.Add('<w:tr>' + IfThen(Text <> '', '<w:trPr>' + Text + '</w:trPr>'));
    C := 0;
    while C < ColCount do
    begin
      if C > High(Rows[R].Cells) then
      begin
        { The row is shorter than the others. }
        Cell := Default(TGridCell);
        Cell.Row := R;
        Cell.Col := C;
        Cell.ColSpan := 1;
        Cell.RowSpan := 1;
      end
      else
        Cell := Rows[R].Cells[C];
      Top := Cell;
      if (Cell.Row < R) or (Cell.Col < C) then
        Top := Rows[Cell.Row].Cells[Cell.Col];
      Text := '';
      if Top.RowSpan > 1 then
        Text := IfThen(Cell.Row < R, '<w:vMerge/>', '<w:vMerge w:val="restart"/>');
      Wide := 0;
      if Cell.Col = C then
        Before := Top.ColSpan
      else
        Before := 1;
      for I := C to Min(ColCount, C + Before) - 1 do
        Inc(Wide, Widths[I]);
      if Cell.Node <> nil then
        Track(ooCell, Cell.Node);
      FOut.Add('<w:tc><w:tcPr>' + PropsOfCell(Top.Node, Text, Wide, Before) + '</w:tcPr>');
      State := Default(TListState);
      State.Level := -1;
      I := Length(FOut.Text);
      if (Cell.Node <> nil) and (Cell.Row = R) and (Cell.Col = C) then
        Flow(Cell.Node, nil, State);
      { A cell of Word ends with a paragraph. }
      if (Length(FOut.Text) = I) or
        (Copy(FOut.Text, Length(FOut.Text) - 7, 8) = '</w:tbl>') then
      begin
        Track(ooEmpty, nil);
        FOut.Add('<w:p/>');
      end;
      FOut.Add('</w:tc>');
      Inc(C, Before);
    end;
    FOut.Add('</w:tr>');
  end;
  FOut.Add('</w:tbl>');
end;

{ Pages }

function TOdtReader.HeaderPart(Node: TXmlNode; Header: Boolean): string;
var
  Before: TPartText;
  Name, Tag: string;
  State: TListState;
  Key: string;
begin
  Key := IntToStr(PtrUInt(Node));
  Result := FHeaders.Values[Key];
  if Result <> '' then Exit;
  Name := IfThen(Header, 'header', 'footer');
  Tag := IfThen(Header, 'w:hdr', 'w:ftr');
  Before := FOut;
  FOut := TPartText.Create('word/' + Name + IntToStr(FHeaders.Count + 1) + '.xml');
  FParts.Add(FOut);
  FOut.Origins.Root := Node;
  FPart := opStyles;
  FOut.Add('<' + Tag + '>');
  State := Default(TListState);
  State.Level := -1;
  if Node <> nil then
    Flow(Node, nil, State);
  if (Pos('<w:p>', FOut.Text) = 0) or
    (Copy(FOut.Text, Length(FOut.Text) - 7, 8) = '</w:tbl>') then
  begin
    Track(ooEmpty, nil);
    FOut.Add('<w:p/>');
  end;
  FOut.Add('</' + Tag + '>');
  Name := ExtractFileName(FOut.Origins.PartName);
  Result := FBody.Relate(IfThen(Header, 'header', 'footer'), Name);
  FHeaders.Add(Key + #9 + Result);
  FPart := opContent;
  FOut := Before;
end;

function TOdtReader.SectionXml(const Plan: TSectionPlan): string;
var
  Node, Next, Layout, Item: TXmlNode;
  Page: TOdtPage;
  References, Format: string;
  HasFirst: Boolean;

  { Word takes what a section does not have from the one before. }
  procedure Refer(From: TXmlNode; const Name, Kind: string; Other: TXmlNode = nil);
  var
    Id, Key: string;
    Header: Boolean;
  begin
    Header := Copy(Name, 1, 6) = 'header';
    Key := Copy(Name, 1, 6) + Kind;
    Item := ChildElement(From, 'style:' + Name);
    if Item = nil then
      Item := Other;
    if (Item = nil) or (Item.Attribute('style:display') = 'false') then
    begin
      if FGiven.IndexOf(Key) < 0 then Exit;
      Id := HeaderPart(nil, Header);
    end
    else
    begin
      Id := HeaderPart(Item, Header);
      FGiven.Add(Key);
    end;
    References := References + '<w:' + Copy(Name, 1, 6) + 'Reference w:type="' + Kind +
      '" r:id="' + Id + '"/>';
  end;

begin
  Node := FSource.FindNode('style:master-page', Plan.Master, opStyles);
  Next := nil;
  Layout := nil;
  if Node <> nil then
  begin
    Layout := FSource.FindNode('style:page-layout', Node.Attribute('style:page-layout-name'),
      opStyles);
    if (Node.Attribute('style:next-style-name') <> '') and
      (Node.Attribute('style:next-style-name') <> Plan.Master) then
      Next := FSource.FindNode('style:master-page', Node.Attribute('style:next-style-name'),
        opStyles);
  end;
  Page := PageOf(Layout);
  References := '';
  HasFirst := False;
  if Next <> nil then
  begin
    { A page of its own at the start is the first page of the section. }
    HasFirst := True;
    Refer(Node, 'header', 'first');
    Refer(Node, 'footer', 'first');
    Node := Next;
  end
  else if (ChildElement(Node, 'style:header-first') <> nil) or
    (ChildElement(Node, 'style:footer-first') <> nil) then
  begin
    HasFirst := True;
    Refer(Node, 'header-first', 'first');
    Refer(Node, 'footer-first', 'first');
  end;
  Refer(Node, 'header', 'default');
  Refer(Node, 'footer', 'default');
  if FAnyLeft then
  begin
    Refer(Node, 'header-left', 'even', ChildElement(Node, 'style:header'));
    Refer(Node, 'footer-left', 'even', ChildElement(Node, 'style:footer'));
  end;
  Item := ColumnsOf(Plan.Columns);
  if Item <> nil then
  begin
    Page.Columns := EnsureRange(StrToIntDef(Item.Attribute('fo:column-count'), 1), 1, 40);
    Page.Gap := TwipsOf(Item.Attribute('fo:column-gap'));
  end;
  Format := '';
  if (Page.Format <> '') and (Page.Format <> '1') then
    Format := ' w:fmt="' + WordNumberFormat(Page.Format) + '"';
  if Plan.Start >= 0 then
    Format := Format + ' w:start="' + IntToStr(Plan.Start) + '"';
  Result := '<w:sectPr>' + References + '<w:type w:val="' + Plan.Kind + '"/><w:pgSz w:w="' +
    IntToStr(Page.Width) + '" w:h="' + IntToStr(Page.Height) + '"' +
    IfThen(Page.Landscape, ' w:orient="landscape"') + '/><w:pgMar w:top="' +
    IntToStr(Page.Top) + '" w:right="' + IntToStr(Page.Right) + '" w:bottom="' +
    IntToStr(Page.Bottom) + '" w:left="' + IntToStr(Page.Left) + '" w:header="' +
    IntToStr(Page.Header) + '" w:footer="' + IntToStr(Page.Footer) + '" w:gutter="0"/>' +
    IfThen(Format <> '', '<w:pgNumType' + Format + '/>');
  if Page.Columns > 1 then
    Result := Result + '<w:cols w:num="' + IntToStr(Page.Columns) + '" w:space="' +
      IntToStr(Page.Gap) + '"/>';
  if HasFirst then
    Result := Result + '<w:titlePg/>';
  if Page.Grid > 0 then
    Result := Result + '<w:docGrid w:type="lines" w:linePitch="' + IntToStr(Page.Grid) + '"/>';
  Result := Result + '</w:sectPr>';
end;

procedure TOdtReader.AddSection(Index: Integer);
var
  Origin: TOdtOrigin;
begin
  Origin := Track(ooSection, FPages[Index].Columns);
  Origin.Master := FPages[Index].Master;
  FOut.Add(FBreakSections[Index]);
end;

procedure TOdtReader.EndSection(Index: Integer);
begin
  Track(ooEmpty, nil);
  FOut.Add('<w:p><w:pPr>');
  AddSection(Index);
  FOut.Add('</w:pPr></w:p>');
end;

function TOdtReader.ColumnsOf(Node: TXmlNode): TXmlNode;
var
  Style: TOdtStyle;
begin
  Result := nil;
  if Node = nil then Exit;
  Style := FSource.Find('section', Node.Attribute('text:style-name'), opContent);
  if Style = nil then Exit;
  Result := ChildElement(Style.Node.Child('style:section-properties'), 'style:columns');
  if (Result <> nil) and (StrToIntDef(Result.Attribute('fo:column-count'), 1) < 2) then
    Result := nil;
end;

{ Every master page that a paragraph or a table names begins a section, and so does text in
  columns. }
procedure TOdtReader.FindSections;
var
  Last: TXmlNode;
  Current: TSectionPlan;
  HasAny: Boolean;
  { The text of columns is over, and more may follow. }
  HasEnded: Boolean;

  procedure Close;
  begin
    SetLength(FPages, Length(FPages) + 1);
    FPages[High(FPages)] := Current;
    FBreakSections.Add(SectionXml(Current));
  end;

  procedure Next(const Plan: TSectionPlan);
  begin
    if HasAny then
    begin
      FBreaks.Add(Last);
      Close;
    end;
    Current := Plan;
  end;

  procedure EndColumns;
  var
    Plan: TSectionPlan;
  begin
    if not HasEnded then Exit;
    HasEnded := False;
    Plan := Current;
    Plan.Columns := nil;
    Plan.Start := -1;
    Plan.Kind := 'continuous';
    Next(Plan);
  end;

  procedure Look(Node: TXmlNode);
  var
    Item: TXmlNode;
    Style: TOdtStyle;
    Props: TOdtProps;
    Family, Master: string;
    Plan: TSectionPlan;
  begin
    for Item in Node.Items do
    begin
      if Item.Kind <> xnElement then Continue;
      if (Item.Name = 'text:p') or (Item.Name = 'text:h') or (Item.Name = 'table:table') then
      begin
        Family := IfThen(Item.Name = 'table:table', 'table', 'paragraph');
        Style := FSource.Find(Family, Item.Attribute(IfThen(Family = 'table',
          'table:style-name', 'text:style-name')), opContent);
        Master := MasterOf(FSource, Style);
        if Master <> '' then
        begin
          HasEnded := False;
          Plan := Current;
          Plan.Master := Master;
          Plan.Kind := 'nextPage';
          Props := TOdtProps.Create;
          try
            FSource.Collect(Style, 'style:' + Family + '-properties', Props);
            Plan.Start := StrToIntDef(Props['style:page-number'], -1);
          finally
            Props.Free;
          end;
          Next(Plan);
        end;
        EndColumns;
        HasAny := True;
        Last := Item;
      end
      else if ColumnsOf(Item) <> nil then
      begin
        Plan := Current;
        Plan.Columns := Item;
        Plan.Start := -1;
        if HasAny then
          Plan.Kind := 'continuous';
        Next(Plan);
        HasEnded := False;
        Look(Item);
        HasEnded := HasAny;
      end
      else if IsOdtContainer(Item) then
        Look(Item);
    end;
  end;

var
  Item: TXmlNode;
begin
  HasAny := False;
  HasEnded := False;
  Last := nil;
  Current := Default(TSectionPlan);
  Current.Master := FirstMasterOf(FSource);
  Current.Start := -1;
  Current.Kind := 'nextPage';
  for Item in FSource.Roots[opStyles].Items do
    if Item.Name = 'office:master-styles' then
      FAnyLeft := (Pos('<style:header-left', Item.Write) > 0) or
        (Pos('<style:footer-left', Item.Write) > 0);
  Look(FSource.Text);
  { The last one belongs to the body. }
  Close;
end;

procedure TOdtReader.Pack(NowUtc: TDateTime);
const
  Head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10;
var
  Spaces, Name, Text: string;
  Item: TPartText;
  I, K: Integer;

  { The numbers of the places grow with what is written before the text. }
  procedure AddPart(Part: TPartText; const Before, Behind, ContentType: string);
  var
    J: Integer;
  begin
    for J := 0 to Part.Origins.Count - 1 do
      Inc(Part.Origins[J].Start, Length(Before));
    AddEntry(Part.Origins.PartName, Before + Part.Text + Behind, ContentBase + ContentType +
      '+xml');
    if Part.Relations <> '' then
      AddEntry('word/_rels/' + ExtractFileName(Part.Origins.PartName) + '.rels', Head +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        Part.Relations + '</Relationships>', '');
    FBridge.Parts.Add(Part.Origins);
    Part.Origins := nil;
  end;

begin
  Spaces := '';
  I := 0;
  while I < High(WordNamespaces) do
  begin
    Spaces := Spaces + ' ' + WordNamespaces[I] + '="' + WordNamespaces[I + 1] + '"';
    Inc(I, 2);
  end;
  Spaces := Spaces + ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/' +
    'wordprocessingShape"';
  FBody.Relate('styles', 'styles.xml');
  FBody.Relate('numbering', 'numbering.xml');
  FBody.Relate('settings', 'settings.xml');
  for I := 0 to FParts.Count - 1 do
  begin
    { The text begins with the root, which has a name of five letters. }
    Item := TPartText(FParts[I]);
    Name := ExtractFileName(Item.Origins.PartName);
    Item.Text := Copy(Item.Text, 1, 6) + Spaces + Copy(Item.Text, 7, MaxInt);
    for K := 0 to Item.Origins.Count - 1 do
      Inc(Item.Origins[K].Start, Length(Spaces));
    AddPart(Item, Head, '', Copy(Name, 1, 6));
  end;
  if FFootnotes.Text <> '' then
  begin
    FBody.Relate('footnotes', 'footnotes.xml');
    AddPart(FFootnotes, Head + '<w:footnotes' + Spaces + '>', '</w:footnotes>', 'footnotes');
  end;
  if FEndnotes.Text <> '' then
  begin
    FBody.Relate('endnotes', 'endnotes.xml');
    AddPart(FEndnotes, Head + '<w:endnotes' + Spaces + '>', '</w:endnotes>', 'endnotes');
  end;
  AddPart(FBody, Head + '<w:document' + Spaces + '><w:body>', '</w:body></w:document>',
    'document.main');
  AddEntry('word/styles.xml', Head + '<w:styles' + Spaces + '>' + FStyleText + '</w:styles>',
    ContentBase + 'styles+xml');
  AddEntry('word/numbering.xml', Head + '<w:numbering' + Spaces + '>' + FAbstracts + FNumbers +
    '</w:numbering>', ContentBase + 'numbering+xml');
  Text := BlankPart('word/settings.xml');
  if FAnyLeft then
    Text := StringReplace(Text, '<w:compat>', '<w:evenAndOddHeaders/><w:compat>', []);
  AddEntry('word/settings.xml', Text, ContentBase + 'settings+xml');
  AddEntry('_rels/.rels', BlankPart('_rels/.rels'), '');
  Text := '';
  for Name in ['png:png', 'jpg:jpeg', 'jpeg:jpeg', 'gif:gif', 'bmp:bmp'] do
    Text := Text + '<Default Extension="' + Copy(Name, 1, Pos(':', Name) - 1) +
      '" ContentType="image/' + Copy(Name, Pos(':', Name) + 1, 9) + '"/>';
  AddEntry('[Content_Types].xml', Head + '<Types xmlns="http://schemas.openxmlformats.org/' +
    'package/2006/content-types"><Default Extension="rels" ContentType="application/' +
    'vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ' +
    'ContentType="application/xml"/>' + Text + FTypes + '</Types>', '');
  FBridge.Bytes := BuildZip(FEntries, NowUtc);
end;

procedure TOdtReader.Read(NowUtc: TDateTime);
var
  State: TListState;
begin
  FBody := TPartText.Create('word/document.xml');
  FFootnotes := TPartText.Create('word/footnotes.xml');
  FEndnotes := TPartText.Create('word/endnotes.xml');
  try
    FOut := FBody;
    FPart := opContent;
    ReadStyles;
    FindSections;
    State := Default(TListState);
    State.Level := -1;
    Flow(FSource.Text, nil, State);
    if (Pos('<w:p>', FBody.Text) = 0) or
      (Copy(FBody.Text, Length(FBody.Text) - 7, 8) = '</w:tbl>') then
    begin
      Track(ooEmpty, nil);
      FOut.Add('<w:p/>');
    end;
    AddSection(FBreakSections.Count - 1);
    Pack(NowUtc);
  finally
    FBody.Free;
    FFootnotes.Free;
    FEndnotes.Free;
  end;
end;

function ReadOdt(const Bytes: TBytes; NowUtc: TDateTime): TOdtBridge;
var
  Reader: TOdtReader;
begin
  Result := TOdtBridge.Create;
  try
    Result.Source := TOdtFile.Create(Bytes);
    Reader := TOdtReader.Create(Result);
    try
      Reader.Read(NowUtc);
    finally
      Reader.Free;
    end;
  except
    Result.Free;
    raise;
  end;
end;

end.
