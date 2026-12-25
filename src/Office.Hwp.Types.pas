{ What a Hangul document (.hwp and .hwpx) is made of, whichever of the two files it came from.
  The words and the numbers are those of the binary file: HWPX says the same things with names.

  Lengths are in HWPUNIT, 7200 to the inch. The text of a paragraph is kept in units of UTF-16
  as in the file: what is no letter stands there as a control of eight units, and places in the
  text count these, too. }
unit Office.Hwp.Types;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes;

type
  EHwpFile = class(Exception);

  { $00BBGGRR }
  THwpColor = LongWord;

  { Seven kinds of letters have a font and a look each: Hangul, Latin, Hanja, Japanese, other,
    symbols, and what the user made. }
  THwpScript = 0..6;

  { A look of letters. Two are the same when all of their bytes are. }
  THwpLook = packed record
    Fonts: array[THwpScript] of Word;
    { Per cent }
    Ratios: array[THwpScript] of Byte;
    Spacings: array[THwpScript] of ShortInt;
    Sizes: array[THwpScript] of Byte;
    Offsets: array[THwpScript] of ShortInt;
    { 100 for a point }
    Height: LongInt;
    Attr: LongWord;
    ShadowX, ShadowY: ShortInt;
    Color, UnderlineColor, ShadeColor, ShadowColor: THwpColor;
    BorderFill: Word;
    StrikeColor: THwpColor;
    function Bold: Boolean;
    function Italic: Boolean;
    { 0 none, 1 below, 3 above }
    function Underline: Integer;
    function UnderlineShape: Integer;
    function Strike: Boolean;
    function Superscript: Boolean;
    function Subscript: Boolean;
    procedure SetBold(Value: Boolean);
    procedure SetItalic(Value: Boolean);
    procedure SetUnderline(Value: Integer);
    procedure SetStrike(Value: Boolean);
    { 1 raised, -1 lowered, 0 none }
    procedure SetVertical(Value: Integer);
    procedure SetFont(Index: Integer);
  end;

  THwpAlign = (haJustify, haLeft, haRight, haCenter, haDistribute, haSplit);
  THwpSpacing = (hsPercent, hsFixed, hsBetween, hsMinimum);
  THwpHead = (hhNone, hhOutline, hhNumber, hhBullet);

  { A look of paragraphs. The margins, the indent and the space before and after are twice as
    large as they are on paper. }
  THwpParaLook = packed record
    Attr1: LongWord;
    Left, Right, Indent, Before, After: LongInt;
    { The spacing for programs before 2007, whose kind is in Attr1 }
    OldSpacing: LongInt;
    TabDef, Numbering, BorderFill: Word;
    { Left, right, top, bottom }
    BorderOffsets: array[0..3] of SmallInt;
    Attr2, Attr3, Spacing, Level8: LongWord;
    function Align: THwpAlign;
    function SpacingKind: THwpSpacing;
    { Per cent, or a length that is twice as large as on paper }
    function SpacingValue: Integer;
    function Head: THwpHead;
    { From 0 }
    function Level: Integer;
    procedure SetAlign(Value: THwpAlign);
    procedure SetSpacing(Kind: THwpSpacing; Value: Integer);
    procedure SetHead(Kind: THwpHead; ALevel, ANumbering: Integer);
  end;

  THwpBorder = record
    { 0 none, 1 solid, 2 dashes, 3 dots and so on, and an index into HwpLineWidths }
    Kind, Width: Byte;
    Color: THwpColor;
  end;

  THwpColors = array of THwpColor;
  THwpInts = array of LongInt;

  THwpFill = record
    { 1 color, 2 picture, 4 ramp. More than one can be set. }
    Kinds: LongWord;
    Color, PatternColor: THwpColor;
    { -1 for none }
    Pattern: LongInt;
    { 1 linear, 2 radial, 3 conical, 4 square }
    Ramp: Byte;
    Angle, CenterX, CenterY, Steps: LongInt;
    RampCenter: Byte;
    RampPlaces: THwpInts;
    RampColors: THwpColors;
    PictureMode: Byte;
    Contrast, Bright: ShortInt;
    Effect: Byte;
    { From 1. 0 is none. }
    Picture: Word;
    Alpha: Byte;
    function Equals(const Other: THwpFill): Boolean;
    procedure Clear;
    procedure SetColor(Value: THwpColor);
  end;

  THwpBorderFill = record
    Attr: Word;
    { Left, right, top, bottom }
    Sides: array[0..3] of THwpBorder;
    Diagonal: THwpBorder;
    Fill: THwpFill;
    function Equals(const Other: THwpBorderFill): Boolean;
  end;

  THwpFont = record
    Name: string;
    { 1 TrueType, 2 a font of Hangul itself }
    Kind: Byte;
    { A font that stands for it }
    Substitute, BaseName: string;
  end;

  THwpTab = record
    { Twice as large as on paper }
    Pos: LongInt;
    { 0 left, 1 right, 2 center, 3 decimal }
    Kind: Byte;
    { 0 none, 1 solid, 2 dashes, 3 dots and so on }
    Leader: Byte;
  end;
  THwpTabDef = record
    Attr: LongWord;
    Tabs: array of THwpTab;
  end;

  THwpLevel = record
    Attr: LongWord;
    WidthAdjust, Distance: SmallInt;
    Look: LongWord;
    { "^1." and so on }
    Text: string;
    Start: LongWord;
    function NumberKind: Integer;
  end;
  THwpNumbering = record
    Start: Word;
    Levels: array[0..9] of THwpLevel;
  end;

  THwpBullet = record
    Head: THwpLevel;
    Sign, CheckedSign: string;
    Picture: Word;
  end;

  THwpStyle = record
    Name, EnglishName: string;
    { 0 for paragraphs, 1 for letters }
    Kind: Byte;
    Next: Byte;
    Language: SmallInt;
    ParaLook, Look: Word;
  end;

  THwpBinary = record
    { 0 a link, 1 in the file, 2 an object }
    Kind: Byte;
    { The name of its part or stream, or the path of a link }
    Path: string;
    Extension: string;
    { HWP packs these streams or not. }
    Packed_: Boolean;
    { The id that HWPX has for it }
    Id: string;
    { Of one that is not in a file yet }
    Data: TBytes;
  end;

  { A line as Hangul has placed it. Start is a place in the text. The heights are measured from
    the top of the column, or of what the text is in. }
  THwpLine = packed record
    Start, Y, Height, TextHeight, Baseline, Spacing, X, Width: LongInt;
    { 1 first line of a page, 2 first line of a column }
    Flags: LongWord;
  end;
  THwpLines = array of THwpLine;

  THwpRun = record
    Start, Look: LongInt;
  end;
  THwpRuns = array of THwpRun;

  { Something about a part of the text, such as the color of a marker. Its kind is in the highest
    byte of the tag. }
  THwpRange = record
    Start, Finish: LongInt;
    Tag: LongWord;
  end;

  { Something of HWPX inside of the text that takes no place in it }
  THwpMark = record
    Pos: LongInt;
    Xml: string;
  end;

  { A part of the file that something was read from. Strings are shared, so this costs little. }
  THwpSource = record
    Data: RawByteString;
    { From 1 }
    Start, Size: Integer;
    { The binary file, or HWPX }
    IsXml: Boolean;
    function IsGiven: Boolean;
    function Text: RawByteString;
  end;

  THwpControl = class;
  THwpList = class;
  THwpControls = array of THwpControl;

  THwpPara = class
  public
    { The text with its controls, without the end of the paragraph }
    Text: UnicodeString;
    { For the units of the text that are larger than one letter, in their order }
    Controls: THwpControls;
    Runs: THwpRuns;
    Lines: THwpLines;
    Ranges: array of THwpRange;
    Marks: array of THwpMark;
    Look: Integer;
    Style: Integer;
    { 1 new section, 2 new columns, 4 new page, 8 new column }
    Breaks: Byte;
    { What follows in the header of the binary file }
    HeaderTail: RawByteString;
    { Records of it that are not known here, such as memos behind the last paragraph }
    Tail: RawByteString;
    Source: THwpSource;
    { No longer as in the file, or something in it is not }
    Touched: Boolean;
    { The lines are no longer those of the text. }
    LinesStale: Boolean;
    List: THwpList;
    { For who lays the text out }
    Layout: TObject;
    destructor Destroy; override;
    { With everything in it. The copy belongs to no list. }
    function Clone: THwpPara;
    { It and everything that it is in are no longer as in the file. }
    procedure Touch;
    procedure TouchText;
    procedure DropLayout;
    { How many units belong together at a place: 1, 2 or 8 }
    function UnitsAt(Index: Integer): Integer;
    { The control at a place, or nil }
    function ControlAt(Index: Integer): THwpControl;
    { The number of the control at or behind a place }
    function ControlIndex(Index: Integer): Integer;
    function PlaceOf(Control: THwpControl): Integer;
    { The number of the run with the unit at a place }
    function RunAt(Index: Integer): Integer;
    function LookAt(Index: Integer): Integer;
    { The letters alone }
    function PlainText(Start: Integer = 0; Finish: Integer = MaxInt): string;
    { Changes the text, and keeps the runs, the ranges and the marks at their letters. Controls
      in the removed part are freed. }
    procedure Remove(Start, Count: Integer);
    procedure Insert(Start: Integer; const AText: UnicodeString; ALook: Integer);
    procedure InsertControl(Start: Integer; Control: THwpControl; ALook: Integer);
    procedure SetLook(Start, Finish, ALook: Integer);
    { Everything behind a place goes to a new paragraph. }
    function Split(Index: Integer): THwpPara;
    { Adds what is in the other one, which is empty then }
    procedure Join(Other: THwpPara);
    procedure MergeRuns;
  end;
  THwpParas = array of THwpPara;

  { Paragraphs one after another: the text of a section, of a cell and so on }
  THwpList = class
  private
    FItems: THwpParas;
    function GetCount: Integer;
    function GetItem(Index: Integer): THwpPara;
  public
    { What it is in, or nil for the text of a section }
    Owner: THwpControl;
    { Counts up with every change below it }
    Version: Int64;
    destructor Destroy; override;
    procedure Add(Para: THwpPara);
    procedure InsertAt(Index: Integer; Para: THwpPara);
    { The paragraph is no longer in the list, and not freed. }
    function Take(Index: Integer): THwpPara;
    procedure Delete(Index: Integer);
    procedure Clear;
    function IndexOf(Para: THwpPara): Integer;
    procedure CloneTo(Target: THwpList);
    procedure Touch;
    property Count: Integer read GetCount;
    property Items[Index: Integer]: THwpPara read GetItem; default;
  end;

  THwpControl = class
  public
    { Four letters, the first one in the highest byte }
    Id: LongWord;
    { What the binary file says about it behind its id. For most controls this is all. }
    Data: RawByteString;
    Source: THwpSource;
    Touched: Boolean;
    Para: THwpPara;
    { Of what counts up by itself, such as notes and the numbers of pictures. Who lays the text
      out sets it. }
    Number: Integer;
    constructor Create(AId: LongWord); virtual;
    procedure Touch;
    { The same class with everything in it }
    function Clone: THwpControl;
    { The texts inside }
    function ListCount: Integer; virtual;
    function ListAt(Index: Integer): THwpList; virtual;
    { The letter that stands for it in the text }
    function Code: Word;
  protected
    procedure CopyTo(Target: THwpControl); virtual;
  end;
  THwpControlClass = class of THwpControl;

  THwpWrap = (hwSquare, hwTopBottom, hwBehind, hwInFront);

  THwpCaption = class
  public
    { 0 left, 1 right, 2 above, 3 below }
    Side: Integer;
    { Goes over the margins of the object, too }
    FullSize: Boolean;
    Width, Gap, MaxWidth: LongInt;
    ListAttr: LongWord;
    List: THwpList;
    constructor Create(AOwner: THwpControl);
    destructor Destroy; override;
  end;

  { What tables, shapes, pictures and formulas have in common }
  THwpObject = class(THwpControl)
  public
    Attr: LongWord;
    OffsetY, OffsetX, Width, Height, ZOrder: LongInt;
    { Left, right, top, bottom }
    Margins: array[0..3] of SmallInt;
    InstanceId: LongWord;
    KeepsPage: LongInt;
    Description: string;
    Caption: THwpCaption;
    destructor Destroy; override;
    function IsLetter: Boolean;
    function Wrap: THwpWrap;
    { 0 paper, 1 page, 2 paragraph }
    function VertRel: Integer;
    { 0 paper, 1 page, 2 column, 3 paragraph }
    function HorzRel: Integer;
    { 0 top or left, 1 center, 2 bottom or right, 3 inside, 4 outside }
    function VertAlign: Integer;
    function HorzAlign: Integer;
    procedure SetBits(Shift, Mask, Value: Integer);
    procedure SetIsLetter(Value: Boolean);
    procedure SetWrap(Value: THwpWrap);
    function ListCount: Integer; override;
    function ListAt(Index: Integer): THwpList; override;
  protected
    procedure CopyTo(Target: THwpControl); override;
  end;

  THwpCell = class
  public
    Col, Row, ColSpan, RowSpan: Integer;
    Width, Height: LongInt;
    Margins: array[0..3] of SmallInt;
    BorderFill: Integer;
    ListAttr: LongWord;
    { 1 has its own margins, 4 is a heading, and so on }
    Flags: Word;
    { What the binary file has behind that, with the name of the field }
    Tail: RawByteString;
    Name: string;
    Source: THwpSource;
    List: THwpList;
    { For who lays the text out }
    Layout: TObject;
    constructor Create(AOwner: THwpControl);
    destructor Destroy; override;
    function Clone(AOwner: THwpControl): THwpCell;
    { 0 top, 1 center, 2 bottom }
    function VertAlign: Integer;
    procedure SetVertAlign(Value: Integer);
    function IsUpright: Boolean;
  end;
  THwpCells = array of THwpCell;

  THwpZone = record
    Row1, Col1, Row2, Col2, BorderFill: Integer;
  end;

  THwpTable = class(THwpObject)
  public
    { 1 breaks between rows, 2 and 3 inside of cells, too. 4 repeats the heading. }
    TableAttr: LongWord;
    RowCount, ColCount: Integer;
    CellSpacing: SmallInt;
    { Of cells that have none of their own }
    Padding: array[0..3] of SmallInt;
    BorderFill: Integer;
    Zones: array of THwpZone;
    TableTail: RawByteString;
    { In the order of the rows }
    Cells: THwpCells;
    destructor Destroy; override;
    function CellAt(Row, Col: Integer): THwpCell;
    function CellOf(List: THwpList): THwpCell;
    procedure SortCells;
    function ListCount: Integer; override;
    function ListAt(Index: Integer): THwpList; override;
    { The left edges of the columns, and the width behind them }
    function ColumnPlaces: THwpInts;
    { The heights that the cells ask for, with the rows of merged cells filled up }
    function RowHeights: THwpInts;
    function CellMargin(Cell: THwpCell; Side: Integer): Integer;
  protected
    procedure CopyTo(Target: THwpControl); override;
  end;

  THwpDrawingKind = (hdUnknown, hdRect, hdLine, hdEllipse, hdArc, hdPolygon, hdCurve, hdPicture,
    hdOle, hdGroup, hdConnector, hdText, hdChart);

  THwpPoint = record
    X, Y: LongInt;
  end;

  THwpMatrix = array[0..5] of Double;

  { One shape, or a group of them }
  THwpDrawing = class
  public
    Kind: THwpDrawingKind;
    { In the group }
    X, Y: LongInt;
    { The size that its points are in, and the size that it has }
    OwnWidth, OwnHeight, Width, Height: LongInt;
    Flip: LongWord;
    Angle: SmallInt;
    CenterX, CenterY: LongInt;
    { x' = 0 x + 1 y + 2 and y' = 3 x + 4 y + 5, from its points to the object }
    Matrix: THwpMatrix;
    LineColor: THwpColor;
    LineWidth: LongInt;
    { The kind of the line in the lowest six bits, then its ends and arrows }
    LineAttr: LongWord;
    Fill: THwpFill;
    ShadowKind, ShadowColor: LongWord;
    ShadowX, ShadowY: LongInt;
    { Per cent of round corners, or the kind of an arc }
    Round: Byte;
    Points: array of THwpPoint;
    { 0 a line to the next point, 1 a curve }
    Segments: TBytes;
    { From 1 }
    Picture: Integer;
    CropLeft, CropTop, CropRight, CropBottom: LongInt;
    PictureWidth, PictureHeight: LongInt;
    PictureContrast, PictureBright: ShortInt;
    PictureEffect: Byte;
    { 0 for opaque, 100 for nothing }
    Transparency: Byte;
    Text: THwpList;
    TextMargins: array[0..3] of SmallInt;
    { 0 top, 1 center, 2 bottom }
    TextAlign: Integer;
    { Of a word that is drawn as a picture }
    ArtText, ArtFont: string;
    Items: array of THwpDrawing;
    { Something else than its text is no longer as in the file. }
    Changed: Boolean;
    constructor Create(AKind: THwpDrawingKind);
    destructor Destroy; override;
    function Clone(AOwner: THwpControl): THwpDrawing;
    procedure NeedText(AOwner: THwpControl);
  end;

  THwpShape = class(THwpObject)
  public
    Drawing: THwpDrawing;
    destructor Destroy; override;
    function ListCount: Integer; override;
    function ListAt(Index: Integer): THwpList; override;
  protected
    procedure CopyTo(Target: THwpControl); override;
  end;

  THwpEquation = class(THwpObject)
  public
    Script: string;
    FontSize: LongInt;
    Color: THwpColor;
    Baseline: SmallInt;
    Version, Font: string;
  protected
    procedure CopyTo(Target: THwpControl); override;
  end;

  { A button, a box to check, a list or a field of a form }
  THwpForm = class(THwpObject)
  public
    { 0 button, 1 box to check, 2 list, 3 one of several, 4 text }
    Kind: Integer;
    Caption_, Text: string;
    Checked: Boolean;
    ForeColor, BackColor: THwpColor;
  protected
    procedure CopyTo(Target: THwpControl); override;
  end;

  { A header, a footer, a note or a hidden comment }
  THwpText = class(THwpControl)
  public
    List: THwpList;
    ListData: RawByteString;
    constructor Create(AId: LongWord); override;
    destructor Destroy; override;
    { Of headers and footers: 0 on all pages, 1 on even ones, 2 on odd ones }
    function Pages: Integer;
    function IsNote: Boolean;
    function ListCount: Integer; override;
    function ListAt(Index: Integer): THwpList; override;
  protected
    procedure CopyTo(Target: THwpControl); override;
  end;

  THwpField = class(THwpControl)
  public
    Properties: LongWord;
    Command: string;
    FieldId: LongWord;
    { That a form has given it }
    Name: string;
  protected
    procedure CopyTo(Target: THwpControl); override;
  end;

  THwpPageDef = record
    Width, Height, Left, Right, Top, Bottom, Header, Footer, Gutter: LongInt;
    { 1 lies on its side }
    Attr: LongWord;
    function Landscape: Boolean;
    { As it lies }
    function PaperWidth: Integer;
    function PaperHeight: Integer;
  end;

  THwpNoteLook = record
    Attr: LongWord;
    UserSign, Prefix, Suffix: WideChar;
    Start: Word;
    LineLength: LongInt;
    LineAbove, LineBelow, Between: SmallInt;
    LineKind, LineWidth: Byte;
    LineColor: THwpColor;
  end;

  THwpPageBorder = record
    Attr: LongWord;
    { Left, right, top, bottom }
    Offsets: array[0..3] of SmallInt;
    BorderFill: Integer;
  end;

  { What is on every page behind the text }
  THwpMaster = class
  public
    { 0 all pages, 1 even, 2 odd }
    Pages: Integer;
    { For the last page or one page, which only some have }
    Extra: Boolean;
    Overlaps: Boolean;
    Width, Height: LongInt;
    List: THwpList;
    { The part of HWPX that it is in }
    Part: string;
    constructor Create(AOwner: THwpControl);
    destructor Destroy; override;
  end;

  THwpSectionDef = class(THwpControl)
  public
    Flags: LongWord;
    ColumnGap, LineGrid, LetterGrid: SmallInt;
    TabStop: LongInt;
    Outline: Integer;
    FirstPage, FirstPicture, FirstTable, FirstEquation: Word;
    Page: THwpPageDef;
    Footnotes, Endnotes: THwpNoteLook;
    { For all, even and odd pages }
    Borders: array[0..2] of THwpPageBorder;
    Masters: array of THwpMaster;
    destructor Destroy; override;
    function ListCount: Integer; override;
    function ListAt(Index: Integer): THwpList; override;
  protected
    procedure CopyTo(Target: THwpControl); override;
  end;

  THwpColumnDef = class(THwpControl)
  public
    { 1 fills the columns evenly, 2 is side by side }
    Kind: Integer;
    Count: Integer;
    { 1 from the right, 2 mirrored }
    Direction: Integer;
    SameWidth: Boolean;
    Gap: LongInt;
    { Shares of 32768 }
    Widths, Gaps: THwpInts;
    LineKind, LineWidth: Byte;
    LineColor: THwpColor;
    constructor Create(AId: LongWord); override;
    { Rebuilds what the binary file says }
    procedure Pack;
  protected
    procedure CopyTo(Target: THwpControl); override;
  end;

const
  NoHwpColor = $FFFFFFFF;

  idSection = $73656364;
  idColumns = $636F6C64;
  idTable = $74626C20;
  idEquation = $65716564;
  idShape = $67736F20;
  idForm = $666F726D;
  idHeader = $68656164;
  idFooter = $666F6F74;
  idFootnote = $666E2020;
  idEndnote = $656E2020;
  idAutoNumber = $61746E6F;
  idNewNumber = $6E776E6F;
  idPageNumber = $70676E70;
  idPageControl = $70676374;
  idPageHide = $70676864;
  idIndexMark = $6964786D;
  idBookmark = $626F6B6D;
  idCompose = $74637073;
  idRuby = $74647574;
  idComment = $74636D74;
  idTitleOn = $4D746974;
  idTitleOff = $4D69676E;
  idFieldLink = $25686C6B;
  idFieldClick = $25636C6B;
  idFieldMemo = $25256D65;
  idFieldUnknown = $25756E6B;

  { In millimeters }
  HwpLineWidths: array[0..15] of Double = (0.1, 0.12, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7,
    1, 1.5, 2, 3, 4, 5);
  { Letters that stand for a control with something behind it }
  ControlCodes = [1, 2, 3, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23];
  { Those that take eight units }
  WideCodes = [1..9, 11, 12, 14..23];

function HwpIdText(Id: LongWord): string;
function IsFieldId(Id: LongWord): Boolean;
function ControlClassOf(Id: LongWord): THwpControlClass;
function NewHwpControl(Id: LongWord): THwpControl;
{ Eight units for a control or a tab }
function ControlUnits(Code: Word; Id: LongWord): UnicodeString;
function TabUnits(Width: LongInt = 0; Leader: Integer = 0; Kind: Integer = 0): UnicodeString;
function HwpLineWidthIndex(Millimeters: Double): Integer;
function HwpSource(const Data: RawByteString; Start, Size: Integer; IsXml: Boolean): THwpSource;
function SameLook(const A, B: THwpLook): Boolean;
function SameParaLook(const A, B: THwpParaLook): Boolean;
{ How a number is written: 0 for 1 2 3, 1 for circles, 8 for 가 나 다 and so on }
function HwpNumberText(Number, Kind: Integer): string;
{ Which of the seven fonts a letter takes }
function HwpScriptOf(Code: LongWord): THwpScript;

implementation

uses
  Math, Office.Drawio.Xml;

{ Helpers }

function HwpIdText(Id: LongWord): string;
begin
  Result := Chr(Id shr 24) + Chr((Id shr 16) and $FF) + Chr((Id shr 8) and $FF) + Chr(Id and $FF);
end;

function IsFieldId(Id: LongWord): Boolean;
begin
  Result := Id shr 24 = Ord('%');
end;

function ControlClassOf(Id: LongWord): THwpControlClass;
begin
  case Id of
    idSection: Result := THwpSectionDef;
    idColumns: Result := THwpColumnDef;
    idTable: Result := THwpTable;
    idShape: Result := THwpShape;
    idEquation: Result := THwpEquation;
    idForm: Result := THwpForm;
    idHeader, idFooter, idFootnote, idEndnote, idComment: Result := THwpText;
  else
    if IsFieldId(Id) then
      Result := THwpField
    else
      Result := THwpControl;
  end;
end;

function NewHwpControl(Id: LongWord): THwpControl;
begin
  Result := ControlClassOf(Id).Create(Id);
end;

function ControlUnits(Code: Word; Id: LongWord): UnicodeString;
begin
  SetLength(Result, 8);
  FillChar(Result[1], 16, 0);
  Result[1] := WideChar(Code);
  Result[2] := WideChar(Id and $FFFF);
  Result[3] := WideChar(Id shr 16);
  Result[8] := WideChar(Code);
end;

function TabUnits(Width, Leader, Kind: Integer): UnicodeString;
begin
  Result := ControlUnits(9, LongWord(Width));
  Result[4] := WideChar((Kind and $FF) shl 8 or Leader and $FF);
end;

function HwpLineWidthIndex(Millimeters: Double): Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 1 to High(HwpLineWidths) do
    if Abs(HwpLineWidths[I] - Millimeters) < Abs(HwpLineWidths[Result] - Millimeters) then
      Result := I;
end;

function HwpSource(const Data: RawByteString; Start, Size: Integer; IsXml: Boolean): THwpSource;
begin
  Result.Data := Data;
  Result.Start := Start;
  Result.Size := Size;
  Result.IsXml := IsXml;
end;

function SameLook(const A, B: THwpLook): Boolean;
begin
  Result := CompareMem(@A, @B, SizeOf(THwpLook));
end;

function SameParaLook(const A, B: THwpParaLook): Boolean;
begin
  Result := CompareMem(@A, @B, SizeOf(THwpParaLook));
end;

const
  Syllables: array[0..13] of string = ('가', '나', '다', '라', '마', '바', '사', '아', '자', '차',
    '카', '타', '파', '하');
  Consonants: array[0..13] of string = ('ㄱ', 'ㄴ', 'ㄷ', 'ㄹ', 'ㅁ', 'ㅂ', 'ㅅ', 'ㅇ', 'ㅈ', 'ㅊ',
    'ㅋ', 'ㅌ', 'ㅍ', 'ㅎ');
  HangulDigits: array[0..9] of string = ('영', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구');
  HanjaDigits: array[0..9] of string = ('零', '一', '二', '三', '四', '五', '六', '七', '八', '九');
  Stems: array[0..9] of string = ('갑', '을', '병', '정', '무', '기', '경', '신', '임', '계');
  HanjaStems: array[0..9] of string = ('甲', '乙', '丙', '丁', '戊', '己', '庚', '辛', '壬', '癸');

function RomanText(Number: Integer): string;
const
  Values: array[0..12] of Integer = (1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1);
  Signs: array[0..12] of string = ('M', 'CM', 'D', 'CD', 'C', 'XC', 'L', 'XL', 'X', 'IX', 'V',
    'IV', 'I');
var
  I: Integer;
begin
  Result := '';
  if Number > 3999 then Exit(IntToStr(Number));
  for I := 0 to 12 do
    while Number >= Values[I] do
    begin
      Result := Result + Signs[I];
      Dec(Number, Values[I]);
    end;
end;

function EastText(Number: Integer; const Digits: array of string; const Ten, Hundred,
  Thousand: string): string;

  procedure Add(Digit: Integer; const Place: string);
  begin
    if Digit = 0 then Exit;
    if (Digit > 1) or (Place = '') then
      Result := Result + Digits[Digit];
    Result := Result + Place;
  end;

begin
  Result := '';
  if Number > 9999 then Exit(IntToStr(Number));
  if Number = 0 then Exit(Digits[0]);
  Add(Number div 1000, Thousand);
  Add(Number div 100 mod 10, Hundred);
  Add(Number div 10 mod 10, Ten);
  Add(Number mod 10, '');
end;

function HwpNumberText(Number, Kind: Integer): string;
var
  Index: Integer;
begin
  Result := IntToStr(Number);
  if Number <= 0 then Exit;
  Index := Number - 1;
  case Kind of
    1:
      if Number <= 20 then
        Result := CodePointToUtf8($2460 + Index)
      else if Number <= 35 then
        Result := CodePointToUtf8($3251 + Number - 21)
      else if Number <= 50 then
        Result := CodePointToUtf8($32B1 + Number - 36);
    2: Result := RomanText(Number);
    3: Result := LowerCase(RomanText(Number));
    4: Result := StringOfChar(Chr(65 + Index mod 26), Index div 26 + 1);
    5: Result := StringOfChar(Chr(97 + Index mod 26), Index div 26 + 1);
    6:
      if Number <= 26 then
        Result := CodePointToUtf8($24B6 + Index);
    7:
      if Number <= 26 then
        Result := CodePointToUtf8($24D0 + Index);
    8: Result := Syllables[Index mod 14];
    9: Result := CodePointToUtf8($326E + Index mod 14);
    10: Result := Consonants[Index mod 14];
    11: Result := CodePointToUtf8($3260 + Index mod 14);
    12: Result := EastText(Number, HangulDigits, '십', '백', '천');
    13: Result := EastText(Number, HanjaDigits, '十', '百', '千');
    14:
      if Number <= 10 then
        Result := CodePointToUtf8($3280 + Index);
    15: Result := Stems[Index mod 10];
    16: Result := HanjaStems[Index mod 10];
  end;
end;

function HwpScriptOf(Code: LongWord): THwpScript;
begin
  case Code of
    $20..$7E, $A0..$24F, $1E00..$1EFF: Result := 1;
    $1100..$11FF, $3130..$318F, $A960..$A97F, $AC00..$D7FF: Result := 0;
    $3040..$30FF, $31F0..$31FF: Result := 3;
    $2E80..$2FDF, $3400..$9FFF, $F900..$FAFF, $20000..$2FFFF: Result := 2;
    $250..$FFF, $1200..$1DFF: Result := 4;
    $E000..$F8FF, $F0000..$10FFFF: Result := 6;
    $2000..$2BFF, $3000..$303F, $3200..$33FF, $FE00..$FFEF: Result := 5;
  else
    Result := 4;
  end;
end;

{ THwpLook }

function THwpLook.Bold: Boolean;
begin
  Result := Attr and 2 <> 0;
end;

function THwpLook.Italic: Boolean;
begin
  Result := Attr and 1 <> 0;
end;

function THwpLook.Underline: Integer;
begin
  Result := (Attr shr 2) and 3;
  if Result = 2 then
    Result := 0;
end;

function THwpLook.UnderlineShape: Integer;
begin
  Result := (Attr shr 4) and 15;
end;

function THwpLook.Strike: Boolean;
begin
  Result := (Attr shr 18 and 7 <> 0) and (Attr shr 26 and 15 <= 12);
end;

function THwpLook.Superscript: Boolean;
begin
  Result := Attr and (1 shl 15) <> 0;
end;

function THwpLook.Subscript: Boolean;
begin
  Result := Attr and (1 shl 16) <> 0;
end;

procedure THwpLook.SetBold(Value: Boolean);
begin
  Attr := Attr and not LongWord(2) or LongWord(Ord(Value)) shl 1;
end;

procedure THwpLook.SetItalic(Value: Boolean);
begin
  Attr := Attr and not LongWord(1) or LongWord(Ord(Value));
end;

procedure THwpLook.SetUnderline(Value: Integer);
begin
  Attr := Attr and not LongWord($FC) or LongWord(Value and 3) shl 2;
  if Value <> 0 then
    UnderlineColor := Color;
end;

procedure THwpLook.SetStrike(Value: Boolean);
begin
  Attr := Attr and not LongWord($3C1C0000) or LongWord(Ord(Value)) shl 18;
  if Value then
    StrikeColor := Color;
end;

procedure THwpLook.SetVertical(Value: Integer);
begin
  Attr := Attr and not LongWord($18000);
  if Value > 0 then
    Attr := Attr or 1 shl 15
  else if Value < 0 then
    Attr := Attr or 1 shl 16;
end;

procedure THwpLook.SetFont(Index: Integer);
var
  I: THwpScript;
begin
  for I := Low(I) to High(I) do
    Fonts[I] := Index;
end;

{ THwpParaLook }

function THwpParaLook.Align: THwpAlign;
begin
  Result := THwpAlign(Min((Attr1 shr 2) and 7, 5));
end;

function THwpParaLook.SpacingKind: THwpSpacing;
begin
  { Only the smallest height is told in the newer field alone. }
  if Attr3 and $1F = 3 then
    Result := hsMinimum
  else
    Result := THwpSpacing(Min(Attr1 and 3, 2));
end;

function THwpParaLook.SpacingValue: Integer;
begin
  if Attr3 and $1F = 3 then
    Result := Integer(Spacing)
  else
    Result := OldSpacing;
end;

function THwpParaLook.Head: THwpHead;
begin
  Result := THwpHead((Attr1 shr 23) and 3);
end;

function THwpParaLook.Level: Integer;
begin
  Result := Max((Attr1 shr 25) and 7, Min(Level8, 9));
end;

procedure THwpParaLook.SetAlign(Value: THwpAlign);
begin
  Attr1 := Attr1 and not LongWord($1C) or LongWord(Ord(Value)) shl 2;
end;

procedure THwpParaLook.SetSpacing(Kind: THwpSpacing; Value: Integer);
begin
  { Programs before 2007 know no smallest height. }
  Attr1 := Attr1 and not LongWord(3) or LongWord(Ord(Kind) mod 3);
  Attr3 := Attr3 and not LongWord($1F) or LongWord(Ord(Kind));
  OldSpacing := Value;
  Spacing := Value;
end;

procedure THwpParaLook.SetHead(Kind: THwpHead; ALevel, ANumbering: Integer);
begin
  Attr1 := Attr1 and not LongWord($0F800000) or LongWord(Ord(Kind)) shl 23 or
    LongWord(Min(ALevel, 7)) shl 25;
  Level8 := 0;
  if ALevel > 6 then
    Level8 := ALevel;
  Numbering := ANumbering;
end;

{ THwpFill }

procedure THwpFill.Clear;
begin
  Self := Default(THwpFill);
  Color := NoHwpColor;
  Pattern := -1;
end;

procedure THwpFill.SetColor(Value: THwpColor);
begin
  Clear;
  if Value = NoHwpColor then Exit;
  Kinds := 1;
  Color := Value;
end;

function THwpFill.Equals(const Other: THwpFill): Boolean;
var
  I: Integer;
begin
  Result := (Kinds = Other.Kinds) and (Color = Other.Color) and
    (PatternColor = Other.PatternColor) and (Pattern = Other.Pattern) and (Ramp = Other.Ramp) and
    (Angle = Other.Angle) and (CenterX = Other.CenterX) and (CenterY = Other.CenterY) and
    (Steps = Other.Steps) and (RampCenter = Other.RampCenter) and
    (Length(RampPlaces) = Length(Other.RampPlaces)) and
    (Length(RampColors) = Length(Other.RampColors)) and (PictureMode = Other.PictureMode) and
    (Contrast = Other.Contrast) and (Bright = Other.Bright) and (Effect = Other.Effect) and
    (Picture = Other.Picture) and (Alpha = Other.Alpha);
  if not Result then Exit;
  for I := 0 to High(RampPlaces) do
    Result := Result and (RampPlaces[I] = Other.RampPlaces[I]);
  for I := 0 to High(RampColors) do
    Result := Result and (RampColors[I] = Other.RampColors[I]);
end;

function SameBorder(const A, B: THwpBorder): Boolean;
begin
  Result := (A.Kind = B.Kind) and (A.Width = B.Width) and (A.Color = B.Color);
end;

function THwpBorderFill.Equals(const Other: THwpBorderFill): Boolean;
var
  I: Integer;
begin
  Result := (Attr = Other.Attr) and SameBorder(Diagonal, Other.Diagonal) and
    Fill.Equals(Other.Fill);
  for I := 0 to 3 do
    Result := Result and SameBorder(Sides[I], Other.Sides[I]);
end;

function THwpLevel.NumberKind: Integer;
begin
  Result := (Attr shr 5) and $1F;
end;

{ THwpSource }

function THwpSource.IsGiven: Boolean;
begin
  Result := Size > 0;
end;

function THwpSource.Text: RawByteString;
begin
  Result := Copy(Data, Start, Size);
end;

{ THwpPara }

destructor THwpPara.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Controls) do
    Controls[I].Free;
  Layout.Free;
  inherited Destroy;
end;

procedure THwpPara.DropLayout;
begin
  FreeAndNil(Layout);
end;

function THwpPara.Clone: THwpPara;
var
  I: Integer;
begin
  Result := THwpPara.Create;
  Result.Text := Text;
  SetLength(Result.Controls, Length(Controls));
  for I := 0 to High(Controls) do
  begin
    Result.Controls[I] := Controls[I].Clone;
    Result.Controls[I].Para := Result;
  end;
  Result.Runs := Copy(Runs);
  Result.Lines := Copy(Lines);
  Result.Ranges := Copy(Ranges);
  Result.Marks := Copy(Marks);
  Result.Look := Look;
  Result.Style := Style;
  Result.Breaks := Breaks;
  Result.HeaderTail := HeaderTail;
  Result.Tail := Tail;
  Result.Source := Source;
  Result.Touched := Touched;
  Result.LinesStale := LinesStale;
end;

procedure THwpPara.Touch;
begin
  Touched := True;
  DropLayout;
  if List <> nil then
    List.Touch;
end;

procedure THwpPara.TouchText;
begin
  LinesStale := True;
  Touch;
end;

function THwpPara.UnitsAt(Index: Integer): Integer;
begin
  Result := 1;
  if (Index < 0) or (Index >= Length(Text)) then Exit;
  if Ord(Text[Index + 1]) < 32 then
  begin
    if Ord(Text[Index + 1]) in WideCodes then
      Result := Min(8, Length(Text) - Index);
  end
  else if (Text[Index + 1] >= #$D800) and (Text[Index + 1] < #$DC00) and
    (Index + 1 < Length(Text)) and (Text[Index + 2] >= #$DC00) and (Text[Index + 2] < #$E000) then
    Result := 2;
end;

function THwpPara.ControlIndex(Index: Integer): Integer;
var
  At: Integer;
begin
  Result := 0;
  if Controls = nil then Exit;
  At := 0;
  while (At < Index) and (At < Length(Text)) do
  begin
    if Ord(Text[At + 1]) in ControlCodes then
      Inc(Result);
    Inc(At, UnitsAt(At));
  end;
end;

function THwpPara.ControlAt(Index: Integer): THwpControl;
var
  Number: Integer;
begin
  Result := nil;
  if (Index < 0) or (Index >= Length(Text)) or not (Ord(Text[Index + 1]) in ControlCodes) then
    Exit;
  Number := ControlIndex(Index);
  if Number < Length(Controls) then
    Result := Controls[Number];
end;

function THwpPara.PlaceOf(Control: THwpControl): Integer;
var
  At, Number: Integer;
begin
  At := 0;
  Number := 0;
  while At < Length(Text) do
  begin
    if Ord(Text[At + 1]) in ControlCodes then
    begin
      if (Number < Length(Controls)) and (Controls[Number] = Control) then
        Exit(At);
      Inc(Number);
    end;
    Inc(At, UnitsAt(At));
  end;
  Result := -1;
end;

function THwpPara.RunAt(Index: Integer): Integer;
begin
  Result := High(Runs);
  while (Result > 0) and (Runs[Result].Start > Index) do
    Dec(Result);
end;

function THwpPara.LookAt(Index: Integer): Integer;
begin
  if Runs = nil then Exit(0);
  Result := Runs[RunAt(Index)].Look;
end;

function THwpPara.PlainText(Start, Finish: Integer): string;
var
  Letters: UnicodeString;
  At, Step: Integer;
  Code: Word;
begin
  Letters := '';
  At := Max(0, Start);
  while At < Min(Finish, Length(Text)) do
  begin
    Step := UnitsAt(At);
    Code := Ord(Text[At + 1]);
    case Code of
      9: Letters := Letters + #9;
      10: Letters := Letters + #10;
      24: Letters := Letters + #$00AD;
      30: Letters := Letters + #$00A0;
      31: Letters := Letters + ' ';
    else
      if Code >= 32 then
        Letters := Letters + Copy(Text, At + 1, Step);
    end;
    Inc(At, Step);
  end;
  Result := UTF8Encode(Letters);
end;

procedure THwpPara.MergeRuns;
var
  I, Count: Integer;
begin
  Count := 0;
  for I := 0 to High(Runs) do
    { Of two at the same place the last one counts. }
    if (Count > 0) and (Runs[Count - 1].Start >= Runs[I].Start) then
      Runs[Count - 1].Look := Runs[I].Look
    else if ((Count = 0) or (Runs[Count - 1].Look <> Runs[I].Look)) and
      ((I = 0) or (Runs[I].Start < Length(Text))) then
    begin
      Runs[Count] := Runs[I];
      Inc(Count);
    end;
  SetLength(Runs, Count);
  if Count > 0 then
    Runs[0].Start := 0;
  { Two that became the same when one between them went }
  Count := 1;
  for I := 1 to High(Runs) do
    if Runs[I].Look <> Runs[Count - 1].Look then
    begin
      Runs[Count] := Runs[I];
      Inc(Count);
    end;
  if Runs <> nil then
    SetLength(Runs, Count);
end;

procedure THwpPara.Remove(Start, Count: Integer);
var
  I, First, Behind, Kept, LastLook: Integer;

  procedure Pull(var Place: LongInt);
  begin
    if Place >= Start + Count then
      Dec(Place, Count)
    else if Place > Start then
      Place := Start;
  end;

begin
  Count := Min(Count, Length(Text) - Start);
  if Count <= 0 then Exit;
  First := ControlIndex(Start);
  Behind := ControlIndex(Start + Count);
  LastLook := LookAt(Start);
  for I := First to Behind - 1 do
    if I < Length(Controls) then
      Controls[I].Free;
  if Behind > First then
    System.Delete(Controls, First, Behind - First);
  System.Delete(Text, Start + 1, Count);
  for I := 0 to High(Runs) do
    Pull(Runs[I].Start);
  MergeRuns;
  { An empty paragraph keeps the look that its text had. }
  if (Text = '') and (Runs <> nil) then
  begin
    SetLength(Runs, 1);
    Runs[0].Start := 0;
    Runs[0].Look := LastLook;
  end;
  Kept := 0;
  for I := 0 to High(Ranges) do
  begin
    Pull(Ranges[I].Start);
    Pull(Ranges[I].Finish);
    if Ranges[I].Finish <= Ranges[I].Start then Continue;
    Ranges[Kept] := Ranges[I];
    Inc(Kept);
  end;
  SetLength(Ranges, Kept);
  for I := 0 to High(Marks) do
    Pull(Marks[I].Pos);
  TouchText;
end;

procedure THwpPara.Insert(Start: Integer; const AText: UnicodeString; ALook: Integer);
var
  I, Count, Index: Integer;
begin
  Count := Length(AText);
  if Count = 0 then Exit;
  Start := EnsureRange(Start, 0, Length(Text));
  System.Insert(AText, Text, Start + 1);
  if Runs = nil then
    Runs := [Default(THwpRun)];
  { The run that ends here goes on, so that only those behind the place move. }
  for I := 1 to High(Runs) do
    if Runs[I].Start >= Start then
      Inc(Runs[I].Start, Count);
  Index := RunAt(Start);
  if Length(Text) = Count then
    Runs[Index].Look := ALook
  else if Runs[Index].Look <> ALook then
    SetLook(Start, Start + Count, ALook);
  for I := 0 to High(Ranges) do
  begin
    if Ranges[I].Start >= Start then
      Inc(Ranges[I].Start, Count);
    if Ranges[I].Finish > Start then
      Inc(Ranges[I].Finish, Count);
  end;
  for I := 0 to High(Marks) do
    if Marks[I].Pos >= Start then
      Inc(Marks[I].Pos, Count);
  TouchText;
end;

procedure THwpPara.InsertControl(Start: Integer; Control: THwpControl; ALook: Integer);
var
  Index: Integer;
begin
  Index := ControlIndex(Start);
  Insert(Start, ControlUnits(Control.Code, Control.Id), ALook);
  System.Insert(Control, Controls, Index);
  Control.Para := Self;
end;

procedure THwpPara.SetLook(Start, Finish, ALook: Integer);
var
  Fresh: THwpRuns;
  I, Behind: Integer;

  procedure Add(AStart, Value: Integer);
  begin
    SetLength(Fresh, Length(Fresh) + 1);
    Fresh[High(Fresh)].Start := AStart;
    Fresh[High(Fresh)].Look := Value;
  end;

begin
  if Finish <= Start then Exit;
  Fresh := nil;
  Behind := LookAt(Finish);
  for I := 0 to High(Runs) do
    if Runs[I].Start < Start then
      Add(Runs[I].Start, Runs[I].Look);
  Add(Start, ALook);
  if Finish < Length(Text) then
    Add(Finish, Behind);
  for I := 0 to High(Runs) do
    if Runs[I].Start > Finish then
      Add(Runs[I].Start, Runs[I].Look);
  Runs := Fresh;
  MergeRuns;
  TouchText;
end;

function THwpPara.Split(Index: Integer): THwpPara;
var
  I, First: Integer;
  Range: THwpRange;
  Mark: THwpMark;
begin
  Index := EnsureRange(Index, 0, Length(Text));
  Result := THwpPara.Create;
  Result.Look := Look;
  Result.Style := Style;
  Result.Text := Copy(Text, Index + 1, MaxInt);
  Result.Tail := Tail;
  Tail := '';
  First := ControlIndex(Index);
  Result.Controls := Copy(Controls, First, MaxInt);
  SetLength(Controls, First);
  for I := 0 to High(Result.Controls) do
    Result.Controls[I].Para := Result;
  SetLength(Result.Runs, 1);
  Result.Runs[0].Start := 0;
  if Index > 0 then
    Result.Runs[0].Look := LookAt(Index - Ord(Index = Length(Text)))
  else
    Result.Runs[0].Look := LookAt(0);
  for I := 0 to High(Runs) do
    if Runs[I].Start > Index then
    begin
      SetLength(Result.Runs, Length(Result.Runs) + 1);
      Result.Runs[High(Result.Runs)].Start := Runs[I].Start - Index;
      Result.Runs[High(Result.Runs)].Look := Runs[I].Look;
    end;
  for Range in Ranges do
    if Range.Finish > Index then
    begin
      SetLength(Result.Ranges, Length(Result.Ranges) + 1);
      Result.Ranges[High(Result.Ranges)] := Range;
      Result.Ranges[High(Result.Ranges)].Start := Max(0, Range.Start - Index);
      Result.Ranges[High(Result.Ranges)].Finish := Range.Finish - Index;
    end;
  First := 0;
  for I := 0 to High(Ranges) do
  begin
    Ranges[I].Finish := Min(Ranges[I].Finish, Index);
    if Ranges[I].Finish <= Ranges[I].Start then Continue;
    Ranges[First] := Ranges[I];
    Inc(First);
  end;
  SetLength(Ranges, First);
  First := 0;
  for I := 0 to High(Marks) do
    if Marks[I].Pos > Index then
    begin
      Mark := Marks[I];
      Dec(Mark.Pos, Index);
      SetLength(Result.Marks, Length(Result.Marks) + 1);
      Result.Marks[High(Result.Marks)] := Mark;
    end
    else
    begin
      Marks[First] := Marks[I];
      Inc(First);
    end;
  SetLength(Marks, First);
  SetLength(Text, Index);
  MergeRuns;
  Result.LinesStale := True;
  Result.Touched := True;
  TouchText;
end;

procedure THwpPara.Join(Other: THwpPara);
var
  I, Shift, First: Integer;
begin
  Shift := Length(Text);
  First := Length(Controls);
  SetLength(Controls, First + Length(Other.Controls));
  for I := 0 to High(Other.Controls) do
  begin
    Controls[First + I] := Other.Controls[I];
    Controls[First + I].Para := Self;
  end;
  Other.Controls := nil;
  if (Shift = 0) and (Other.Text <> '') then
    Runs := nil;
  Text := Text + Other.Text;
  if Other.Text <> '' then
    for I := 0 to High(Other.Runs) do
    begin
      SetLength(Runs, Length(Runs) + 1);
      Runs[High(Runs)].Start := Other.Runs[I].Start + Shift;
      Runs[High(Runs)].Look := Other.Runs[I].Look;
    end;
  MergeRuns;
  for I := 0 to High(Other.Ranges) do
  begin
    SetLength(Ranges, Length(Ranges) + 1);
    Ranges[High(Ranges)] := Other.Ranges[I];
    Inc(Ranges[High(Ranges)].Start, Shift);
    Inc(Ranges[High(Ranges)].Finish, Shift);
  end;
  for I := 0 to High(Other.Marks) do
  begin
    SetLength(Marks, Length(Marks) + 1);
    Marks[High(Marks)] := Other.Marks[I];
    Inc(Marks[High(Marks)].Pos, Shift);
  end;
  Other.Text := '';
  Tail := Tail + Other.Tail;
  TouchText;
end;

{ THwpList }

destructor THwpList.Destroy;
begin
  Clear;
  inherited Destroy;
end;

procedure THwpList.Clear;
var
  I: Integer;
begin
  for I := 0 to High(FItems) do
    FItems[I].Free;
  FItems := nil;
end;

function THwpList.GetCount: Integer;
begin
  Result := Length(FItems);
end;

function THwpList.GetItem(Index: Integer): THwpPara;
begin
  Result := FItems[Index];
end;

procedure THwpList.Add(Para: THwpPara);
begin
  SetLength(FItems, Length(FItems) + 1);
  FItems[High(FItems)] := Para;
  Para.List := Self;
end;

procedure THwpList.InsertAt(Index: Integer; Para: THwpPara);
begin
  System.Insert(Para, FItems, Index);
  Para.List := Self;
  Touch;
end;

function THwpList.Take(Index: Integer): THwpPara;
begin
  Result := FItems[Index];
  Result.List := nil;
  System.Delete(FItems, Index, 1);
  Touch;
end;

procedure THwpList.Delete(Index: Integer);
begin
  Take(Index).Free;
end;

function THwpList.IndexOf(Para: THwpPara): Integer;
var
  I: Integer;
begin
  for I := 0 to High(FItems) do
    if FItems[I] = Para then
      Exit(I);
  Result := -1;
end;

procedure THwpList.CloneTo(Target: THwpList);
var
  I: Integer;
begin
  Target.Clear;
  SetLength(Target.FItems, Length(FItems));
  for I := 0 to High(FItems) do
  begin
    Target.FItems[I] := FItems[I].Clone;
    Target.FItems[I].List := Target;
  end;
end;

procedure THwpList.Touch;
begin
  Inc(Version);
  if Owner <> nil then
    Owner.Touch;
end;

{ THwpControl }

constructor THwpControl.Create(AId: LongWord);
begin
  inherited Create;
  Id := AId;
end;

procedure THwpControl.Touch;
begin
  Touched := True;
  if Para <> nil then
    Para.Touch;
end;

function THwpControl.Clone: THwpControl;
begin
  Result := THwpControlClass(ClassType).Create(Id);
  CopyTo(Result);
end;

procedure THwpControl.CopyTo(Target: THwpControl);
begin
  Target.Data := Data;
  Target.Source := Source;
  Target.Touched := Touched;
end;

function THwpControl.ListCount: Integer;
begin
  Result := 0;
end;

function THwpControl.ListAt(Index: Integer): THwpList;
begin
  Result := nil;
end;

function THwpControl.Code: Word;
begin
  case Id of
    idSection, idColumns: Result := 2;
    idComment: Result := 15;
    idHeader, idFooter: Result := 16;
    idFootnote, idEndnote: Result := 17;
    idAutoNumber: Result := 18;
    idNewNumber, idPageNumber, idPageControl, idPageHide: Result := 21;
    idBookmark, idIndexMark: Result := 22;
    idCompose, idRuby: Result := 23;
  else
    if IsFieldId(Id) then
      Result := 3
    else
      Result := 11;
  end;
end;

{ THwpCaption }

constructor THwpCaption.Create(AOwner: THwpControl);
begin
  inherited Create;
  Side := 3;
  Gap := 850;
  List := THwpList.Create;
  List.Owner := AOwner;
end;

destructor THwpCaption.Destroy;
begin
  List.Free;
  inherited Destroy;
end;

{ THwpObject }

destructor THwpObject.Destroy;
begin
  Caption.Free;
  inherited Destroy;
end;

procedure THwpObject.CopyTo(Target: THwpControl);
var
  Other: THwpObject;
begin
  inherited CopyTo(Target);
  Other := THwpObject(Target);
  Other.Attr := Attr;
  Other.OffsetY := OffsetY;
  Other.OffsetX := OffsetX;
  Other.Width := Width;
  Other.Height := Height;
  Other.ZOrder := ZOrder;
  Other.Margins := Margins;
  Other.InstanceId := InstanceId;
  Other.KeepsPage := KeepsPage;
  Other.Description := Description;
  if Caption <> nil then
  begin
    Other.Caption := THwpCaption.Create(Other);
    Other.Caption.Side := Caption.Side;
    Other.Caption.FullSize := Caption.FullSize;
    Other.Caption.Width := Caption.Width;
    Other.Caption.Gap := Caption.Gap;
    Other.Caption.MaxWidth := Caption.MaxWidth;
    Other.Caption.ListAttr := Caption.ListAttr;
    Caption.List.CloneTo(Other.Caption.List);
  end;
end;

function THwpObject.IsLetter: Boolean;
begin
  Result := Attr and 1 <> 0;
end;

function THwpObject.Wrap: THwpWrap;
begin
  Result := hwSquare;
  if Attr shr 21 and 7 <= 3 then
    Result := THwpWrap(Attr shr 21 and 7);
end;

function THwpObject.VertRel: Integer;
begin
  Result := Attr shr 3 and 3;
end;

function THwpObject.HorzRel: Integer;
begin
  Result := Attr shr 8 and 3;
end;

function THwpObject.VertAlign: Integer;
begin
  Result := Attr shr 5 and 7;
end;

function THwpObject.HorzAlign: Integer;
begin
  Result := Attr shr 10 and 7;
end;

procedure THwpObject.SetBits(Shift, Mask, Value: Integer);
begin
  Attr := Attr and not (LongWord(Mask) shl Shift) or LongWord(Value and Mask) shl Shift;
end;

procedure THwpObject.SetIsLetter(Value: Boolean);
begin
  SetBits(0, 1, Ord(Value));
end;

procedure THwpObject.SetWrap(Value: THwpWrap);
begin
  SetBits(21, 7, Ord(Value));
end;

function THwpObject.ListCount: Integer;
begin
  Result := Ord(Caption <> nil);
end;

function THwpObject.ListAt(Index: Integer): THwpList;
begin
  Result := Caption.List;
end;

{ THwpCell }

constructor THwpCell.Create(AOwner: THwpControl);
begin
  inherited Create;
  ColSpan := 1;
  RowSpan := 1;
  List := THwpList.Create;
  List.Owner := AOwner;
end;

destructor THwpCell.Destroy;
begin
  Layout.Free;
  List.Free;
  inherited Destroy;
end;

function THwpCell.Clone(AOwner: THwpControl): THwpCell;
begin
  Result := THwpCell.Create(AOwner);
  Result.Col := Col;
  Result.Row := Row;
  Result.ColSpan := ColSpan;
  Result.RowSpan := RowSpan;
  Result.Width := Width;
  Result.Height := Height;
  Result.Margins := Margins;
  Result.BorderFill := BorderFill;
  Result.ListAttr := ListAttr;
  Result.Flags := Flags;
  Result.Tail := Tail;
  Result.Name := Name;
  Result.Source := Source;
  List.CloneTo(Result.List);
end;

function THwpCell.VertAlign: Integer;
begin
  Result := ListAttr shr 21 and 3;
end;

procedure THwpCell.SetVertAlign(Value: Integer);
begin
  ListAttr := ListAttr and not (LongWord(3) shl 21) or LongWord(Value) shl 21;
end;

function THwpCell.IsUpright: Boolean;
begin
  Result := ListAttr shr 16 and 7 <> 0;
end;

{ THwpTable }

destructor THwpTable.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Cells) do
    Cells[I].Free;
  inherited Destroy;
end;

procedure THwpTable.CopyTo(Target: THwpControl);
var
  Other: THwpTable;
  I: Integer;
begin
  inherited CopyTo(Target);
  Other := THwpTable(Target);
  Other.TableAttr := TableAttr;
  Other.RowCount := RowCount;
  Other.ColCount := ColCount;
  Other.CellSpacing := CellSpacing;
  Other.Padding := Padding;
  Other.BorderFill := BorderFill;
  Other.Zones := Copy(Zones);
  Other.TableTail := TableTail;
  SetLength(Other.Cells, Length(Cells));
  for I := 0 to High(Cells) do
    Other.Cells[I] := Cells[I].Clone(Other);
end;

function THwpTable.CellAt(Row, Col: Integer): THwpCell;
var
  I: Integer;
begin
  for I := 0 to High(Cells) do
    if (Row >= Cells[I].Row) and (Row < Cells[I].Row + Cells[I].RowSpan) and
      (Col >= Cells[I].Col) and (Col < Cells[I].Col + Cells[I].ColSpan) then
      Exit(Cells[I]);
  Result := nil;
end;

function THwpTable.CellOf(List: THwpList): THwpCell;
var
  I: Integer;
begin
  for I := 0 to High(Cells) do
    if Cells[I].List = List then
      Exit(Cells[I]);
  Result := nil;
end;

procedure THwpTable.SortCells;
var
  I, J: Integer;
  Cell: THwpCell;
begin
  for I := 1 to High(Cells) do
  begin
    Cell := Cells[I];
    J := I - 1;
    while (J >= 0) and ((Cells[J].Row > Cell.Row) or (Cells[J].Row = Cell.Row) and
      (Cells[J].Col > Cell.Col)) do
    begin
      Cells[J + 1] := Cells[J];
      Dec(J);
    end;
    Cells[J + 1] := Cell;
  end;
end;

function THwpTable.ListCount: Integer;
begin
  Result := Length(Cells) + inherited ListCount;
end;

function THwpTable.ListAt(Index: Integer): THwpList;
begin
  if Index < Length(Cells) then
    Result := Cells[Index].List
  else
    Result := Caption.List;
end;

function THwpTable.CellMargin(Cell: THwpCell; Side: Integer): Integer;
begin
  if Cell.Flags and 1 <> 0 then
    Result := Cell.Margins[Side]
  else
    Result := Padding[Side];
end;

{ Edges that nothing says a place for are spread evenly between those around them. Known goes
  over the spans from the short ones to the long ones. }
function SolveEdges(Count: Integer; const Starts, Spans, Sizes: array of Integer;
  Grows: Boolean): THwpInts;
var
  Size: THwpInts;
  I, J, Span, Sum, Unknown, Missing, Longest: Integer;
begin
  SetLength(Size, Count);
  for I := 0 to Count - 1 do
    Size[I] := -1;
  Longest := 1;
  for I := 0 to High(Spans) do
    Longest := Max(Longest, Spans[I]);
  for Span := 1 to Longest do
    for I := 0 to High(Starts) do
    begin
      if (Spans[I] <> Span) or (Starts[I] < 0) or (Starts[I] + Span > Count) then Continue;
      if Span = 1 then
      begin
        Size[Starts[I]] := Max(Size[Starts[I]], Sizes[I]);
        Continue;
      end;
      Sum := 0;
      Unknown := 0;
      for J := Starts[I] to Starts[I] + Span - 1 do
        if Size[J] < 0 then
          Inc(Unknown)
        else
          Inc(Sum, Size[J]);
      Missing := Sizes[I] - Sum;
      if Unknown > 0 then
      begin
        for J := Starts[I] to Starts[I] + Span - 1 do
          if Size[J] < 0 then
          begin
            Size[J] := Max(0, Missing) div Unknown;
            Dec(Missing, Size[J]);
            Dec(Unknown);
          end;
      end
      else if Grows and (Missing > 0) then
        Inc(Size[Starts[I] + Span - 1], Missing);
    end;
  for I := 0 to Count - 1 do
    Size[I] := Max(0, Size[I]);
  Result := Size;
end;

function THwpTable.ColumnPlaces: THwpInts;
var
  Starts, Spans, Sizes: array of Integer;
  Size: THwpInts;
  I: Integer;
begin
  SetLength(Starts, Length(Cells));
  SetLength(Spans, Length(Cells));
  SetLength(Sizes, Length(Cells));
  for I := 0 to High(Cells) do
  begin
    Starts[I] := Cells[I].Col;
    Spans[I] := Cells[I].ColSpan;
    Sizes[I] := Cells[I].Width;
  end;
  Size := SolveEdges(ColCount, Starts, Spans, Sizes, False);
  SetLength(Result, ColCount + 1);
  Result[0] := 0;
  for I := 1 to ColCount do
    Result[I] := Result[I - 1] + Size[I - 1];
end;

function THwpTable.RowHeights: THwpInts;
var
  Starts, Spans, Sizes: array of Integer;
  I: Integer;
begin
  SetLength(Starts, Length(Cells));
  SetLength(Spans, Length(Cells));
  SetLength(Sizes, Length(Cells));
  for I := 0 to High(Cells) do
  begin
    Starts[I] := Cells[I].Row;
    Spans[I] := Cells[I].RowSpan;
    Sizes[I] := Cells[I].Height;
  end;
  Result := SolveEdges(RowCount, Starts, Spans, Sizes, True);
end;

{ THwpDrawing }

constructor THwpDrawing.Create(AKind: THwpDrawingKind);
begin
  inherited Create;
  Kind := AKind;
  Matrix[0] := 1;
  Matrix[4] := 1;
  Fill.Clear;
end;

destructor THwpDrawing.Destroy;
var
  I: Integer;
begin
  Text.Free;
  for I := 0 to High(Items) do
    Items[I].Free;
  inherited Destroy;
end;

procedure THwpDrawing.NeedText(AOwner: THwpControl);
begin
  if Text <> nil then Exit;
  Text := THwpList.Create;
  Text.Owner := AOwner;
end;

function THwpDrawing.Clone(AOwner: THwpControl): THwpDrawing;
var
  I: Integer;
begin
  Result := THwpDrawing.Create(Kind);
  Result.X := X;
  Result.Y := Y;
  Result.OwnWidth := OwnWidth;
  Result.OwnHeight := OwnHeight;
  Result.Width := Width;
  Result.Height := Height;
  Result.Flip := Flip;
  Result.Angle := Angle;
  Result.CenterX := CenterX;
  Result.CenterY := CenterY;
  Result.Matrix := Matrix;
  Result.LineColor := LineColor;
  Result.LineWidth := LineWidth;
  Result.LineAttr := LineAttr;
  Result.Fill := Fill;
  Result.ShadowKind := ShadowKind;
  Result.ShadowColor := ShadowColor;
  Result.ShadowX := ShadowX;
  Result.ShadowY := ShadowY;
  Result.Round := Round;
  Result.Points := Copy(Points);
  Result.Segments := Copy(Segments);
  Result.Picture := Picture;
  Result.CropLeft := CropLeft;
  Result.CropTop := CropTop;
  Result.CropRight := CropRight;
  Result.CropBottom := CropBottom;
  Result.PictureWidth := PictureWidth;
  Result.PictureHeight := PictureHeight;
  Result.PictureContrast := PictureContrast;
  Result.PictureBright := PictureBright;
  Result.PictureEffect := PictureEffect;
  Result.Transparency := Transparency;
  Result.TextMargins := TextMargins;
  Result.TextAlign := TextAlign;
  Result.ArtText := ArtText;
  Result.ArtFont := ArtFont;
  Result.Changed := Changed;
  if Text <> nil then
  begin
    Result.NeedText(AOwner);
    Text.CloneTo(Result.Text);
  end;
  SetLength(Result.Items, Length(Items));
  for I := 0 to High(Items) do
    Result.Items[I] := Items[I].Clone(AOwner);
end;

{ THwpShape }

destructor THwpShape.Destroy;
begin
  Drawing.Free;
  inherited Destroy;
end;

procedure THwpShape.CopyTo(Target: THwpControl);
begin
  inherited CopyTo(Target);
  if Drawing <> nil then
    THwpShape(Target).Drawing := Drawing.Clone(Target);
end;

{ The texts of a drawing and of all those in it. Index counts down to the one that is wanted. }
function DrawingText(Drawing: THwpDrawing; var Index: Integer): THwpList;
var
  I: Integer;
begin
  Result := nil;
  if Drawing = nil then Exit;
  if Drawing.Text <> nil then
  begin
    if Index = 0 then Exit(Drawing.Text);
    Dec(Index);
  end;
  for I := 0 to High(Drawing.Items) do
  begin
    Result := DrawingText(Drawing.Items[I], Index);
    if Result <> nil then Exit;
  end;
end;

function THwpShape.ListCount: Integer;
var
  Index: Integer;
begin
  Index := MaxInt;
  DrawingText(Drawing, Index);
  Result := MaxInt - Index + inherited ListCount;
end;

function THwpShape.ListAt(Index: Integer): THwpList;
begin
  Result := DrawingText(Drawing, Index);
  if Result = nil then
    Result := Caption.List;
end;

procedure THwpEquation.CopyTo(Target: THwpControl);
var
  Other: THwpEquation;
begin
  inherited CopyTo(Target);
  Other := THwpEquation(Target);
  Other.Script := Script;
  Other.FontSize := FontSize;
  Other.Color := Color;
  Other.Baseline := Baseline;
  Other.Version := Version;
  Other.Font := Font;
end;

procedure THwpForm.CopyTo(Target: THwpControl);
var
  Other: THwpForm;
begin
  inherited CopyTo(Target);
  Other := THwpForm(Target);
  Other.Kind := Kind;
  Other.Caption_ := Caption_;
  Other.Text := Text;
  Other.Checked := Checked;
  Other.ForeColor := ForeColor;
  Other.BackColor := BackColor;
end;

{ THwpText }

constructor THwpText.Create(AId: LongWord);
begin
  inherited Create(AId);
  List := THwpList.Create;
  List.Owner := Self;
end;

destructor THwpText.Destroy;
begin
  List.Free;
  inherited Destroy;
end;

procedure THwpText.CopyTo(Target: THwpControl);
begin
  inherited CopyTo(Target);
  THwpText(Target).ListData := ListData;
  List.CloneTo(THwpText(Target).List);
end;

function THwpText.Pages: Integer;
begin
  Result := 0;
  if Data <> '' then
    Result := Min(Ord(Data[1]) and 3, 2);
end;

function THwpText.IsNote: Boolean;
begin
  Result := (Id = idFootnote) or (Id = idEndnote);
end;

function THwpText.ListCount: Integer;
begin
  Result := 1;
end;

function THwpText.ListAt(Index: Integer): THwpList;
begin
  Result := List;
end;

procedure THwpField.CopyTo(Target: THwpControl);
var
  Other: THwpField;
begin
  inherited CopyTo(Target);
  Other := THwpField(Target);
  Other.Properties := Properties;
  Other.Command := Command;
  Other.FieldId := FieldId;
  Other.Name := Name;
end;

{ THwpPageDef }

function THwpPageDef.Landscape: Boolean;
begin
  Result := Attr and 1 <> 0;
end;

function THwpPageDef.PaperWidth: Integer;
begin
  if Landscape then
    Result := Height
  else
    Result := Width;
end;

function THwpPageDef.PaperHeight: Integer;
begin
  if Landscape then
    Result := Width
  else
    Result := Height;
end;

{ THwpMaster }

constructor THwpMaster.Create(AOwner: THwpControl);
begin
  inherited Create;
  List := THwpList.Create;
  List.Owner := AOwner;
end;

destructor THwpMaster.Destroy;
begin
  List.Free;
  inherited Destroy;
end;

{ THwpSectionDef }

destructor THwpSectionDef.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Masters) do
    Masters[I].Free;
  inherited Destroy;
end;

procedure THwpSectionDef.CopyTo(Target: THwpControl);
var
  Other: THwpSectionDef;
  I: Integer;
begin
  inherited CopyTo(Target);
  Other := THwpSectionDef(Target);
  Other.Flags := Flags;
  Other.ColumnGap := ColumnGap;
  Other.LineGrid := LineGrid;
  Other.LetterGrid := LetterGrid;
  Other.TabStop := TabStop;
  Other.Outline := Outline;
  Other.FirstPage := FirstPage;
  Other.FirstPicture := FirstPicture;
  Other.FirstTable := FirstTable;
  Other.FirstEquation := FirstEquation;
  Other.Page := Page;
  Other.Footnotes := Footnotes;
  Other.Endnotes := Endnotes;
  Other.Borders := Borders;
  SetLength(Other.Masters, Length(Masters));
  for I := 0 to High(Masters) do
  begin
    Other.Masters[I] := THwpMaster.Create(Other);
    Other.Masters[I].Pages := Masters[I].Pages;
    Other.Masters[I].Extra := Masters[I].Extra;
    Other.Masters[I].Overlaps := Masters[I].Overlaps;
    Other.Masters[I].Width := Masters[I].Width;
    Other.Masters[I].Height := Masters[I].Height;
    Other.Masters[I].Part := Masters[I].Part;
    Masters[I].List.CloneTo(Other.Masters[I].List);
  end;
end;

function THwpSectionDef.ListCount: Integer;
begin
  Result := Length(Masters);
end;

function THwpSectionDef.ListAt(Index: Integer): THwpList;
begin
  Result := Masters[Index].List;
end;

{ THwpColumnDef }

constructor THwpColumnDef.Create(AId: LongWord);
begin
  inherited Create(AId);
  Count := 1;
  SameWidth := True;
end;

procedure THwpColumnDef.CopyTo(Target: THwpControl);
var
  Other: THwpColumnDef;
begin
  inherited CopyTo(Target);
  Other := THwpColumnDef(Target);
  Other.Kind := Kind;
  Other.Count := Count;
  Other.Direction := Direction;
  Other.SameWidth := SameWidth;
  Other.Gap := Gap;
  Other.Widths := Copy(Widths);
  Other.Gaps := Copy(Gaps);
  Other.LineKind := LineKind;
  Other.LineWidth := LineWidth;
  Other.LineColor := LineColor;
end;

procedure THwpColumnDef.Pack;

  procedure Add(Value: LongWord; Size: Integer);
  begin
    while Size > 0 do
    begin
      Data := Data + AnsiChar(Value and $FF);
      Value := Value shr 8;
      Dec(Size);
    end;
  end;

var
  I: Integer;
begin
  Data := '';
  Add(Kind and 3 or Count shl 2 or Direction shl 10 or Ord(SameWidth) shl 12, 2);
  if not SameWidth and (Count > 1) and (Length(Widths) = Count) then
  begin
    Add(0, 2);
    for I := 0 to Count - 1 do
    begin
      Add(LongWord(Widths[I]), 2);
      if I < Length(Gaps) then
        Add(LongWord(Gaps[I]), 2)
      else
        Add(0, 2);
    end;
  end
  else
  begin
    Add(LongWord(Gap), 2);
    Add(0, 2);
  end;
  Add(LineKind, 1);
  Add(LineWidth, 1);
  Add(LineColor, 4);
end;

end.
