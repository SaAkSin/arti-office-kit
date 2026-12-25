unit Office.Hwp.Layout;

{ Puts a document on its pages.

  A file keeps the lines as Hancom Office has placed them last. As long as nothing before them
  has changed they are taken as they are, so a page looks as it did there. Behind the first
  paragraph that was edited, and in files without lines, the text flows anew by the rules below.

  All lengths are in units of the file: 7200 for an inch. }

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Math, Office.Hwp.Types, Office.Hwp.Document;

type
  THwpFrame = class;

  { Something that has a place in a frame. The place counts from the corner of the frame. }
  THwpBox = class
  public
    X, Y, Width, Height: Integer;
    { -1 behind the text, 0 beside it, 1 before it }
    Layer: Integer;
    Order: Integer;
    { The page it is on, for the numbers of pages in the text }
    Page: Integer;
  end;
  THwpBoxes = array of THwpBox;

  THwpLineBox = class(THwpBox)
  public
    Para: THwpPara;
    { The place in the text }
    Start, Finish: Integer;
    { Below the top. It is where the letters stand, or what the next field says. }
    Baseline: Integer;
    { What lies on that line: 0 what the letters stand on, 1 their tops, 2 their middles, 3 their
      bottoms }
    Rests: Integer;
    { The height with what separates it from the next line }
    Full: Integer;
    { Where the column begins, for tabs }
    ColumnX: Integer;
    IsFirst, IsLast: Boolean;
    { Objects that stand in the line like letters. They count from its corner. }
    Items: THwpBoxes;
    { For every unit of the text and one more, from the left end. Empty until Measure }
    Places: THwpInts;
    { Where the number or the bullet stands }
    HeadX: Integer;
    destructor Destroy; override;
    { Where something stands that has this much above and below its own base line }
    function BaseOf(Above, Below: Integer): Integer;
  end;

  THwpObjectBox = class(THwpBox)
  public
    Control: THwpObject;
    { Without the margins and the caption, from the corner of the box }
    InnerX, InnerY, InnerWidth, InnerHeight: Integer;
    Caption: THwpFrame;
    CaptionX, CaptionY: Integer;
    destructor Destroy; override;
  end;

  THwpCellPart = record
    Cell: THwpCell;
    Frame: THwpFrame;
    { In the inner part of the box }
    X, Y, Width, Height: Integer;
    { Where the corner of the frame is, and what of the frame shows }
    TextX, TextY, From, Till: Integer;
    { The cell goes on above or below. }
    IsCutAbove, IsCutBelow: Boolean;
  end;

  { A table, or as much of it as is on one page }
  THwpTableBox = class(THwpObjectBox)
  public
    Parts: array of THwpCellPart;
    { The frames belong to the box and not to the cells. }
    OwnsFrames: Boolean;
    destructor Destroy; override;
    function Table: THwpTable;
  end;

  THwpTextPart = record
    Drawing: THwpDrawing;
    Frame: THwpFrame;
    X, Y, Width, Height, TextY: Integer;
  end;

  THwpShapeBox = class(THwpObjectBox)
  public
    Texts: array of THwpTextPart;
    destructor Destroy; override;
  end;

  { The ground and the border of paragraphs }
  THwpGroundBox = class(THwpBox)
  public
    BorderFill: Integer;
    { Open where the paragraph goes on in another column }
    OpenAbove, OpenBelow: Boolean;
  end;

  { A line between columns or above notes }
  THwpRuleBox = class(THwpBox)
  public
    Kind, LineWidth: Integer;
    Color: THwpColor;
  end;

  { A number of a page that is not in any text }
  THwpNumberBox = class(THwpBox)
  public
    Text: string;
    Align: THwpAlign;
    { -1 for plain letters }
    Look: Integer;
  end;

  { A page, a cell, a box with text and so on }
  THwpFrame = class
  private
    FItems: THwpBoxes;
    FCount: Integer;
    function GetItem(Index: Integer): THwpBox;
  public
    { nil for pages }
    List: THwpList;
    { The height is that of its text. }
    Width, Height: Integer;
    Version: Int64;
    destructor Destroy; override;
    procedure Add(Box: THwpBox);
    { From the back to the front }
    procedure Sort;
    { The lowest place not below Limit where nothing is cut through }
    function BreakAbove(From, Limit: Integer): Integer;
    property Count: Integer read FCount;
    property Items[Index: Integer]: THwpBox read GetItem; default;
  end;

  THwpPage = class(THwpFrame)
  public
    Section: Integer;
    Number: Integer;
    { The size of the paper is that of the frame. This is the part for the text. }
    BodyX, BodyY, BodyWidth, BodyHeight: Integer;
    { The area for headers and footers }
    HeaderY, HeaderHeight, FooterY, FooterHeight: Integer;
    { From 1, or 0 for none }
    BorderFill: Integer;
    BorderX, BorderY, BorderWidth, BorderHeight: Integer;
    { The border and the ground go over the paper. }
    FillsPaper: Boolean;
    HidesBorder, HidesFill: Boolean;
    { The header and the footer that show here, or nil }
    Header, Footer: THwpText;
  end;

  THwpLayout = class
  private
    FDocument: THwpDocument;
    FPages: array of THwpPage;
    FPageCount: Integer;
    FKeepsFrames: Boolean;
    FUsesLines: Boolean;
    function GetPage(Index: Integer): THwpPage;
    procedure AddPage(Page: THwpPage);
    procedure CountNumbers;
    function InfoOf(Para: THwpPara): TObject;
    function MakeFrame(List: THwpList; Width, Page: Integer): THwpFrame;
    function MakeObject(Control: THwpObject; Page: Integer): THwpObjectBox;
    function OuterHeight(Control: THwpObject): Integer;
    procedure FillLine(Line: THwpLineBox);
    procedure HeadOf(Para: THwpPara; out Width: Integer);
  public
    constructor Create(ADocument: THwpDocument);
    destructor Destroy; override;
    procedure Clear;
    { Places everything anew. What has not changed is not measured again. }
    procedure Update;
    { How far a unit of the text moves the pen. Tabs and objects are not told by it. }
    function UnitWidth(Para: THwpPara; Index, Page: Integer): Integer;
    { Fills the places of a line }
    procedure Measure(Line: THwpLineBox);
    { What a control shows between the letters }
    function ShownText(Control: THwpControl; Page: Integer): string;
    { The number or the bullet before a paragraph, and the look it has }
    function HeadText(Para: THwpPara; out Look: Integer): string;
    property Document: THwpDocument read FDocument;
    property PageCount: Integer read FPageCount;
    property Pages[Index: Integer]: THwpPage read GetPage;
    { Whether the lines of the file are used. Only tests turn it off. }
    property UsesLines: Boolean read FUsesLines write FUsesLines;
  end;

{ What a unit below 32 looks like, or the unit itself }
function HwpShownUnit(C: WideChar): WideChar;
{ Where a line that begins at Start would end in this width }
function HwpLineEnd(Layout: THwpLayout; Para: THwpPara; Start, Room: Integer): Integer;

implementation

uses
  Office.Hwp.Fonts;

const
  Endless = 1000000000;

type
  { What is remembered about a paragraph until it changes }
  THwpParaInfo = class
  public
    Head: string;
    HeadLook: Integer;
    HeadLevel: THwpLevel;
    { -1 for not measured }
    HeadWidth: Integer;
    { Units of the text, 0 for the rest of a control }
    Widths: THwpInts;
    { Lines for one width }
    Broken: THwpLines;
    BrokenWidth: Integer;
  end;

  THwpHole = record
    X, Y, Width, Height: Integer;
    { Nothing goes beside it. }
    IsWide: Boolean;
  end;

  THwpSpan = record
    X, Width: Integer;
  end;
  THwpSpans = array of THwpSpan;

  { Fills a frame from above. This one never ends. }
  THwpFlow = class
  public
    L: THwpLayout;
    Frame: THwpFrame;
    { Of the column in the frame }
    Left, Top, Width, Height: Integer;
    { Below the top of the column }
    Cursor: Integer;
    Page: Integer;
    { The places of the lines in the file count. }
    Trusted: Boolean;
    { The lines of the file end where they should. }
    TakesLines: Boolean;
    LastY, Shift: Integer;
    { The lower end of the line that was placed last }
    LineEnd: Integer;
    { The last place before a table that has gone over to other columns, or -Endless }
    Owed: Integer;
    { Nothing is in the column yet. }
    IsFresh: Boolean;
    { Nothing at all was placed before. }
    IsStart: Boolean;
    { A table has gone over to another column since the last line. }
    HasMoved: Boolean;
    Holes: array of THwpHole;
    { The ground of paragraphs that is still growing }
    Ground: THwpGroundBox;
    constructor Create(ALayout: THwpLayout; AFrame: THwpFrame);
    procedure NextColumn; virtual;
    procedure NextPage; virtual;
    function CanMove: Boolean; virtual;
    procedure Area(Rel: Integer; Upright: Boolean; out Start, Size: Integer); virtual;
    procedure ColumnsChange(Para: THwpPara); virtual;
    procedure Controls(Para: THwpPara; Start, Finish: Integer); virtual;
    { How much the notes of a line need below }
    function NeedOf(Para: THwpPara; Start, Finish: Integer): Integer; virtual;
    procedure FlowList(List: THwpList);
    procedure FlowPara(Para: THwpPara);
    procedure EndGround(IsOpen: Boolean);
    procedure GrowGround(Para: THwpPara; const Look: THwpParaLook; Y, AHeight: Integer);
    procedure PlaceObject(Control: THwpObject; ParaTop: Integer);
    procedure PlaceTable(Table: THwpTable; ParaTop: Integer);
    function PlaceTallTable(Para: THwpPara; Start, Finish, Y: Integer): Boolean;
    procedure AddHole(Box: THwpObjectBox; IsWide: Boolean);
    procedure SpansAt(var Y: Integer; AHeight, X, AWidth: Integer; out Spans: THwpSpans);
    function AddLine(Para: THwpPara; const Line: THwpLine; Finish, Y: Integer): THwpLineBox;
    procedure SetLayer(Box: THwpObjectBox);
  end;

  THwpColumn = record
    X, Width: Integer;
  end;

  { Fills the pages of a section }
  THwpPageFlow = class(THwpFlow)
  public
    Sheet: THwpPage;
    Section: Integer;
    Def: THwpSectionDef;
    Paper: THwpPageDef;
    Number: Integer;
    Columns: array of THwpColumn;
    ColumnDef: THwpColumnDef;
    Column: Integer;
    { Where columns of this kind begin on the page, and the lowest end of them }
    ZoneTop, ZoneEnd: Integer;
    Notes: array of THwpFrame;
    NotesHeight: Integer;
    { Notes, or what is left of them, that had no room and go on in the next column }
    Waiting: array of THwpFrame;
    { In force for all, even and odd pages }
    Headers, Footers: array[0..2] of THwpText;
    PageNumber: THwpControl;
    Hidden: LongWord;
    { Of the section }
    IsFirstPage: Boolean;
    constructor Create(ALayout: THwpLayout);
    destructor Destroy; override;
    procedure StartPage;
    procedure FinishPage;
    procedure FinishColumn;
    procedure SetColumns(AControl: THwpColumnDef);
    { What does not fit into the room above the end of the column waits for the next one. }
    procedure AddNote(Note: THwpFrame; Used: Integer);
    procedure EnterColumn(Index: Integer);
    procedure NextColumn; override;
    procedure NextPage; override;
    function CanMove: Boolean; override;
    procedure Area(Rel: Integer; Upright: Boolean; out Start, Size: Integer); override;
    procedure ColumnsChange(Para: THwpPara); override;
    procedure Controls(Para: THwpPara; Start, Finish: Integer); override;
    function NeedOf(Para: THwpPara; Start, Finish: Integer): Integer; override;
    procedure DoSection(Index: Integer);
    procedure PlaceArea(List: THwpList; ListAttr: LongWord; Y, AHeight: Integer);
    procedure AddRule(X, Y, AWidth, AHeight, Kind, LineWidth: Integer; Color: THwpColor);
    procedure PlaceEndnotes(Look: THwpNoteLook; const List: array of THwpText);
  end;

{ Helpers }

function HwpShownUnit(C: WideChar): WideChar;
begin
  case Ord(C) of
    24: Result := '-';
    30: Result := #$00A0;
    31: Result := #$2007;
  else
    Result := C;
  end;
end;

function CodeAt(const Text: UnicodeString; Index: Integer): LongWord;
begin
  Result := Ord(HwpShownUnit(Text[Index + 1]));
  if (Result >= $D800) and (Result < $DC00) and (Index + 1 < Length(Text)) then
    Result := $10000 + (Result - $D800) shl 10 + (Ord(Text[Index + 2]) and $3FF);
end;

function DataWord(const Data: RawByteString; Offset: Integer): Integer;
begin
  Result := 0;
  if Offset + 2 <= Length(Data) then
    Result := Ord(Data[Offset + 1]) + Ord(Data[Offset + 2]) shl 8;
end;

function DataChar(const Data: RawByteString; Offset: Integer): string;
var
  Code: Integer;
  Wide: UnicodeString;
begin
  Code := DataWord(Data, Offset);
  Wide := '';
  if Code >= 32 then
    Wide := WideChar(Code);
  Result := UTF8Encode(Wide);
end;

function DataText(const Data: RawByteString; Offset: Integer): string;
var
  I: Integer;
  Wide: UnicodeString;
begin
  Wide := '';
  for I := 0 to DataWord(Data, Offset) - 1 do
    if Offset + 4 + I * 2 <= Length(Data) then
      Wide := Wide + WideChar(DataWord(Data, Offset + 2 + I * 2));
  Result := UTF8Encode(Wide);
end;

{ Boxes }

destructor THwpLineBox.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Items) do
    Items[I].Free;
  inherited Destroy;
end;

function THwpLineBox.BaseOf(Above, Below: Integer): Integer;
begin
  case Rests of
    1: Result := Above;
    2: Result := Baseline + (Above - Below) div 2;
    3: Result := Height - Below;
  else
    Result := Baseline;
  end;
end;

destructor THwpObjectBox.Destroy;
begin
  Caption.Free;
  inherited Destroy;
end;

destructor THwpTableBox.Destroy;
var
  I: Integer;
begin
  if OwnsFrames then
    for I := 0 to High(Parts) do
      { The same frame shows on every page that the cell is on. The first box keeps it. }
      if not Parts[I].IsCutAbove then
        Parts[I].Frame.Free;
  inherited Destroy;
end;

function THwpTableBox.Table: THwpTable;
begin
  Result := THwpTable(Control);
end;

destructor THwpShapeBox.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Texts) do
    Texts[I].Frame.Free;
  inherited Destroy;
end;

{ THwpFrame }

destructor THwpFrame.Destroy;
var
  I: Integer;
begin
  for I := 0 to FCount - 1 do
    FItems[I].Free;
  inherited Destroy;
end;

function THwpFrame.GetItem(Index: Integer): THwpBox;
begin
  Result := FItems[Index];
end;

procedure THwpFrame.Add(Box: THwpBox);
begin
  if FCount = Length(FItems) then
    SetLength(FItems, Max(4, FCount * 2));
  FItems[FCount] := Box;
  Inc(FCount);
end;

function Rank(Box: THwpBox): Integer;
begin
  if Box is THwpGroundBox then
    Result := 1
  else if Box.Layer <> 0 then
    Result := Box.Layer * 5
  else if Box is THwpLineBox then
    Result := 3
  else
    Result := 2;
end;

procedure THwpFrame.Sort;
var
  I, J: Integer;
  Box: THwpBox;
begin
  { Nearly all are in order already. }
  for I := 1 to FCount - 1 do
  begin
    Box := FItems[I];
    J := I - 1;
    while (J >= 0) and ((Rank(FItems[J]) > Rank(Box)) or
      ((Rank(FItems[J]) = Rank(Box)) and (FItems[J].Order > Box.Order))) do
    begin
      FItems[J + 1] := FItems[J];
      Dec(J);
    end;
    FItems[J + 1] := Box;
  end;
end;

{ The same for a table. It may be cut between its rows, and inside of them where the text of all
  cells ends. The places count from its inner corner. }
function BreakTable(Table: THwpTableBox; Limit: Integer): Integer;
var
  I, Before, Place: Integer;
begin
  Result := Limit;
  repeat
    Before := Result;
    for I := 0 to High(Table.Parts) do
      with Table.Parts[I] do
        if (Y < Result) and (Y + Height > Result) then
        begin
          Place := TextY - From + Frame.BreakAbove(From, Result - TextY + From);
          if Place >= TextY - From + Till then
            { Only the empty rest of the cell is cut. }
            Place := Result;
          if Place <= TextY then
            Place := Y;
          Result := Min(Result, Place);
        end;
  until Result = Before;
end;

function THwpFrame.BreakAbove(From, Limit: Integer): Integer;
var
  I, J, Before, Best, Place: Integer;
  Box: THwpBox;
  Table: THwpTableBox;
begin
  Result := Limit;
  if Height <= Limit then Exit(Height);
  repeat
    Before := Result;
    for I := 0 to FCount - 1 do
    begin
      Box := FItems[I];
      if (Box.Layer <> 0) or (Box is THwpGroundBox) or (Box.Y + Box.Height <= Result) or
        (Box.Y >= Result) then Continue;
      Best := Box.Y;
      Table := nil;
      Place := Box.Y;
      if Box is THwpTableBox then
        Table := THwpTableBox(Box)
      else if Box is THwpLineBox then
        for J := 0 to High(THwpLineBox(Box).Items) do
          if (THwpLineBox(Box).Items[J] is THwpTableBox) and (Table = nil) then
          begin
            Table := THwpTableBox(THwpLineBox(Box).Items[J]);
            Inc(Place, Table.Y);
          end;
      if Table <> nil then
      begin
        Inc(Place, Table.InnerY);
        J := BreakTable(Table, Result - Place);
        if J > 0 then
          Best := Place + J;
      end;
      Result := Min(Result, Best);
    end;
  until Result = Before;
  Result := Max(Result, From);
end;

{ THwpLayout }

constructor THwpLayout.Create(ADocument: THwpDocument);
begin
  inherited Create;
  FDocument := ADocument;
  FKeepsFrames := True;
  FUsesLines := True;
end;

destructor THwpLayout.Destroy;
begin
  Clear;
  inherited Destroy;
end;

procedure THwpLayout.Clear;
var
  I: Integer;
begin
  for I := 0 to FPageCount - 1 do
    FPages[I].Free;
  FPageCount := 0;
end;

function THwpLayout.GetPage(Index: Integer): THwpPage;
begin
  Result := FPages[Index];
end;

procedure THwpLayout.AddPage(Page: THwpPage);
begin
  if FPageCount = Length(FPages) then
    SetLength(FPages, Max(16, FPageCount * 2));
  FPages[FPageCount] := Page;
  Inc(FPageCount);
end;

function THwpLayout.InfoOf(Para: THwpPara): TObject;
var
  Info: THwpParaInfo;
begin
  if Para.Layout = nil then
  begin
    Info := THwpParaInfo.Create;
    Info.HeadWidth := -1;
    Info.HeadLook := -1;
    Para.Layout := Info;
  end;
  Result := Para.Layout;
end;

{ What it is in is measured anew, though it is still as in the file. }
procedure Bump(Para: THwpPara);
begin
  while Para <> nil do
  begin
    if Para.Layout <> nil then
    begin
      THwpParaInfo(Para.Layout).Widths := nil;
      THwpParaInfo(Para.Layout).Broken := nil;
      THwpParaInfo(Para.Layout).HeadWidth := -1;
    end;
    if Para.List = nil then Exit;
    Inc(Para.List.Version);
    if Para.List.Owner = nil then Exit;
    Para := Para.List.Owner.Para;
  end;
end;

procedure THwpLayout.CountNumbers;
type
  TCounts = array[0..9] of Integer;
var
  Counts: TCounts;
  Known: array of TCounts;
  IsKnown: array of Boolean;
  Current: Integer;
  { Page, footnote, endnote, picture, table, formula }
  Next: array[0..6] of Integer;
  Def: THwpSectionDef;

  procedure Head(Para: THwpPara);
  var
    Look: THwpParaLook;
    Numbering: THwpNumbering;
    Bullet: THwpBullet;
    Info: THwpParaInfo;
    Level: THwpLevel;
    Text: string;
    Id, Depth, I, J: Integer;
  begin
    Look := FDocument.ParaLook(Para.Look);
    Text := '';
    FillChar(Level, SizeOf(Level), 0);
    case Look.Head of
      hhBullet:
        begin
          Text := '●';
          Level.Distance := 50;
          Level.Attr := 8;
          Level.Look := $FFFFFFFF;
          if (Look.Numbering > 0) and (Look.Numbering <= Length(FDocument.Bullets)) then
          begin
            Bullet := FDocument.Bullets[Look.Numbering - 1];
            Level := Bullet.Head;
            if Bullet.Picture = 0 then
              Text := Bullet.Sign;
          end;
        end;
      hhNumber, hhOutline:
        begin
          Id := Look.Numbering;
          if (Look.Head = hhOutline) and (Def <> nil) then
            Id := Def.Outline;
          if (Id >= 1) and (Id <= Length(FDocument.Numberings)) then
            Numbering := FDocument.Numberings[Id - 1]
          else if Look.Head = hhOutline then
          begin
            Numbering := DefaultHwpNumbering;
            Id := 0;
          end
          else
            Exit;
          Depth := EnsureRange(Look.Level, 0, 9);
          if Current <> Id then
          begin
            if Current >= 0 then
            begin
              Known[Current] := Counts;
              IsKnown[Current] := True;
            end;
            if IsKnown[Id] then
              Counts := Known[Id]
            else
              for I := Depth to 9 do
                Counts[I] := 0;
            Current := Id;
          end;
          if Counts[Depth] = 0 then
            Counts[Depth] := Max(1, Numbering.Levels[Depth].Start)
          else
            Inc(Counts[Depth]);
          for I := Depth + 1 to 9 do
            Counts[I] := 0;
          Level := Numbering.Levels[Depth];
          I := 1;
          while I <= Length(Level.Text) do
          begin
            if (Level.Text[I] = '^') and (I < Length(Level.Text)) then
            begin
              Inc(I);
              case Level.Text[I] of
                '1'..'9', '0':
                  begin
                    J := (Ord(Level.Text[I]) - Ord('1') + 10) mod 10;
                    Text := Text + HwpNumberText(Max(1, Counts[J]), Numbering.Levels[J].NumberKind);
                  end;
                'n', 'N':
                  begin
                    for J := 0 to Depth do
                    begin
                      if J > 0 then
                        Text := Text + '.';
                      Text := Text + HwpNumberText(Max(1, Counts[J]),
                        Numbering.Levels[J].NumberKind);
                    end;
                    if Level.Text[I] = 'N' then
                      Text := Text + '.';
                  end;
              end;
            end
            else
              Text := Text + Level.Text[I];
            Inc(I);
          end;
        end;
    end;
    if (Text = '') and (Para.Layout = nil) then Exit;
    Info := THwpParaInfo(InfoOf(Para));
    if Info.Head = Text then
    begin
      Info.HeadLevel := Level;
      Exit;
    end;
    Bump(Para);
    Info.Head := Text;
    Info.HeadLevel := Level;
    Info.HeadLook := -1;
    if (Level.Look <> $FFFFFFFF) and (Level.Look < LongWord(Length(FDocument.Looks))) then
      Info.HeadLook := Level.Look;
  end;

  procedure Walk(List: THwpList; Note: Integer);
  var
    I, J, K, Kind, Value: Integer;
    Para: THwpPara;
    Control: THwpControl;
  begin
    for I := 0 to List.Count - 1 do
    begin
      Para := List[I];
      for J := 0 to High(Para.Controls) do
        if Para.Controls[J] is THwpSectionDef then
        begin
          Def := THwpSectionDef(Para.Controls[J]);
          if Def.FirstPicture > 0 then Next[3] := Def.FirstPicture;
          if Def.FirstTable > 0 then Next[4] := Def.FirstTable;
          if Def.FirstEquation > 0 then Next[5] := Def.FirstEquation;
          { Notes may begin anew with every section. }
          if Def.Footnotes.Attr shr 10 and 3 = 1 then Next[1] := Max(1, Def.Footnotes.Start);
          if Def.Endnotes.Attr shr 10 and 3 = 1 then Next[2] := Max(1, Def.Endnotes.Start);
        end;
      Head(Para);
      for J := 0 to High(Para.Controls) do
      begin
        Control := Para.Controls[J];
        Value := Control.Number;
        if Control.Id = idAutoNumber then
        begin
          Kind := DataWord(Control.Data, 0) and 15;
          if (Kind in [1, 2]) and (Note > 0) then
            Value := Note
          else if Kind in [1..5] then
          begin
            Value := Next[Kind];
            Inc(Next[Kind]);
          end;
        end
        else if Control.Id = idNewNumber then
        begin
          Kind := DataWord(Control.Data, 0) and 15;
          if Kind in [1..5] then
            Next[Kind] := Max(1, DataWord(Control.Data, 4));
        end
        else if Control.Id = idFootnote then
        begin
          Value := Next[1];
          Inc(Next[1]);
        end
        else if Control.Id = idEndnote then
        begin
          Value := Next[2];
          Inc(Next[2]);
        end;
        if Value <> Control.Number then
        begin
          Control.Number := Value;
          Bump(Para);
        end;
        for K := 0 to Control.ListCount - 1 do
          if Control is THwpText then
            Walk(Control.ListAt(K), Control.Number)
          else
            Walk(Control.ListAt(K), Note);
      end;
    end;
  end;

var
  I: Integer;
begin
  SetLength(Known, Length(FDocument.Numberings) + 1);
  SetLength(IsKnown, Length(Known));
  FillChar(Counts, SizeOf(Counts), 0);
  Current := -1;
  Def := nil;
  for I := 0 to 6 do
    Next[I] := 1;
  for I := 1 to 5 do
    if FDocument.Starts[I] > 0 then
      Next[I] := FDocument.Starts[I];
  for I := 0 to High(FDocument.Sections) do
    Walk(FDocument.Sections[I].List, 0);
end;

function THwpLayout.HeadText(Para: THwpPara; out Look: Integer): string;
begin
  Look := -1;
  Result := '';
  if Para.Layout = nil then Exit;
  Result := THwpParaInfo(Para.Layout).Head;
  Look := THwpParaInfo(Para.Layout).HeadLook;
  if Look < 0 then
    Look := Para.LookAt(0);
end;

function THwpLayout.ShownText(Control: THwpControl; Page: Integer): string;
var
  Def: THwpSectionDef;
  Look: THwpNoteLook;
  Wide: UnicodeString;
  Kind, I: Integer;
begin
  Result := '';
  case Control.Id of
    idAutoNumber:
      begin
        Kind := DataWord(Control.Data, 0);
        case Kind and 15 of
          0: I := Page;
          6: I := Max(FPageCount, 1);
        else
          I := Control.Number;
        end;
        Result := DataChar(Control.Data, 8) + HwpNumberText(I, Kind shr 4 and $FF) +
          DataChar(Control.Data, 10);
      end;
    idFootnote, idEndnote:
      begin
        Def := nil;
        for I := 0 to High(FDocument.Sections) do
          if FDocument.Sections[I].Def <> nil then
          begin
            Def := FDocument.Sections[I].Def;
            Break;
          end;
        if Def = nil then Exit(IntToStr(Control.Number));
        if Control.Id = idFootnote then
          Look := Def.Footnotes
        else
          Look := Def.Endnotes;
        Result := HwpNumberText(Control.Number, Look.Attr and $FF);
        Wide := Look.Suffix;
        if Look.Suffix >= ' ' then
          Result := Result + UTF8Encode(Wide);
        Wide := Look.Prefix;
        if Look.Prefix >= ' ' then
          Result := UTF8Encode(Wide) + Result;
      end;
    idCompose, idRuby: Result := DataText(Control.Data, 0);
  end;
end;

{ The width of letters in one look }
function TextWidth(Document: THwpDocument; const Text: UnicodeString; const Look: THwpLook): Integer;
var
  I: Integer;
  Code: LongWord;
  Script: THwpScript;
begin
  Result := 0;
  I := 0;
  while I < Length(Text) do
  begin
    Code := CodeAt(Text, I);
    Script := HwpScriptOf(Code);
    Inc(Result, HwpLetterWidth(HwpAdvance(HwpFaceNumber(Document.FontName(Script,
      Look.Fonts[Script])), Code), HwpLetterSize(Look, Script), Look.Ratios[Script],
      Look.Spacings[Script], (Code = 32) or (Code = $A0)));
    Inc(I, 1 + Ord(Code >= $10000));
  end;
end;

procedure THwpLayout.HeadOf(Para: THwpPara; out Width: Integer);
var
  Info: THwpParaInfo;
  Look: THwpLook;
  Index, I, Fixed: Integer;
  Wide: UnicodeString;
begin
  Width := 0;
  if Para.Layout = nil then Exit;
  Info := THwpParaInfo(Para.Layout);
  if Info.Head = '' then Exit;
  if Info.HeadWidth < 0 then
  begin
    HeadText(Para, Index);
    Look := FDocument.Look(Index);
    Wide := UTF8Decode(Info.Head);
    Info.HeadWidth := TextWidth(FDocument, Wide, Look);
    if Info.HeadLevel.Attr and 4 = 0 then
    begin
      { All numbers of a level take the same room. }
      Fixed := 0;
      for I := 1 to Length(Wide) do
        if Ord(Wide[I]) < 128 then
          Inc(Fixed, Look.Height div 2)
        else
          Inc(Fixed, Look.Height);
      Info.HeadWidth := Max(Info.HeadWidth, Fixed);
    end;
    Inc(Info.HeadWidth, Info.HeadLevel.WidthAdjust);
    if Info.HeadLevel.Attr and 16 = 0 then
      Inc(Info.HeadWidth, Look.Height * Info.HeadLevel.Distance div 100)
    else
      Inc(Info.HeadWidth, Info.HeadLevel.Distance);
    Info.HeadWidth := Max(0, Info.HeadWidth);
  end;
  Width := Info.HeadWidth;
end;

function THwpLayout.UnitWidth(Para: THwpPara; Index, Page: Integer): Integer;
var
  Look: THwpLook;
  Code: LongWord;
  Script: THwpScript;
  Control: THwpControl;
begin
  Result := 0;
  Code := CodeAt(Para.Text, Index);
  if Code < 32 then
  begin
    Control := Para.ControlAt(Index);
    if Control = nil then Exit;
    if Control is THwpObject then
    begin
      if THwpObject(Control).IsLetter then
      begin
        Result := THwpObject(Control).Width + THwpObject(Control).Margins[0] +
          THwpObject(Control).Margins[1];
        if (THwpObject(Control).Caption <> nil) and (THwpObject(Control).Caption.Side < 2) then
          Inc(Result, THwpObject(Control).Caption.Width + THwpObject(Control).Caption.Gap);
      end;
      Exit;
    end;
    Look := FDocument.Look(Para.LookAt(Index));
    if (Control is THwpText) and THwpText(Control).IsNote then
      Look.SetVertical(1);
    Exit(TextWidth(FDocument, UTF8Decode(ShownText(Control, Page)), Look));
  end;
  if (Code >= $DC00) and (Code < $E000) then Exit;
  Look := FDocument.Look(Para.LookAt(Index));
  Script := HwpScriptOf(Code);
  Result := HwpLetterWidth(HwpAdvance(HwpFaceNumber(FDocument.FontName(Script,
    Look.Fonts[Script])), Code), HwpLetterSize(Look, Script), Look.Ratios[Script],
    Look.Spacings[Script], (Code = 32) or (Code = $A0));
end;

{ Tabs }

procedure NextTab(const Def: THwpTabDef; From, Limit: Integer; out Place: Integer; out Kind: Byte);
const
  Every = 4000;
var
  I: Integer;
begin
  Kind := 0;
  for I := 0 to High(Def.Tabs) do
    if Def.Tabs[I].Pos div 2 > From + 20 then
    begin
      Place := Def.Tabs[I].Pos div 2;
      Kind := Def.Tabs[I].Kind;
      if Place > Limit then
        Place := Max(Limit, From);
      Exit;
    end;
  if Def.Attr and 2 <> 0 then
  begin
    Place := Max(Limit, From);
    Kind := 1;
    Exit;
  end;
  Place := (From div Every + 1) * Every;
end;

function IsBlank(C: WideChar): Boolean;
begin
  Result := (C = ' ') or (C = #30);
end;

procedure THwpLayout.Measure(Line: THwpLineBox);
var
  Para: THwpPara;
  Look: THwpParaLook;
  Def: THwpTabDef;
  Natural: array of Integer;
  I, J, N, Head, Indent, Room, Pen, Extra, Blanks, Letters, Ends, Shrink, Place, Own, Sum: Integer;
  Kind: Byte;
  IsLoose: Boolean;
begin
  if Line.Places <> nil then Exit;
  Para := Line.Para;
  N := Line.Finish - Line.Start;
  SetLength(Line.Places, N + 1);
  Look := FDocument.ParaLook(Para.Look);
  if Look.TabDef < Length(FDocument.TabDefs) then
    Def := FDocument.TabDefs[Look.TabDef]
  else
  begin
    Def.Attr := 0;
    Def.Tabs := nil;
  end;
  HeadOf(Para, Head);
  Indent := 0;
  if Line.IsFirst then
    Indent := Max(0, Look.Indent div 2)
  else if Look.Indent < 0 then
    Indent := -Look.Indent div 2
  else if (Head > 0) and (THwpParaInfo(Para.Layout).HeadLevel.Attr and 8 <> 0) then
    Indent := Head;
  Line.HeadX := Indent;
  if Line.IsFirst then
    Inc(Indent, Head);
  Room := Line.Width - Indent;
  { Blanks at the end count for nothing. }
  Ends := N;
  while (Ends > 0) and (Para.Text[Line.Start + Ends] in [' ', #10]) do
    Dec(Ends);
  SetLength(Natural, N);
  for I := 0 to N - 1 do
    Natural[I] := 0;
  Pen := 0;
  I := 0;
  Sum := 0;
  Blanks := 0;
  Letters := 0;
  while I < N do
  begin
    if Para.Text[Line.Start + I + 1] = #9 then
    begin
      Own := 0;
      if not Para.LinesStale and FUsesLines and (Line.Start + I + 3 <= Length(Para.Text)) then
        Own := Ord(Para.Text[Line.Start + I + 2]) or Ord(Para.Text[Line.Start + I + 3]) shl 16;
      if (Own <= 0) or (Own > Line.Width) then
      begin
        NextTab(Def, Pen + Indent + Line.X - Line.ColumnX, Line.X - Line.ColumnX + Line.Width,
          Place, Kind);
        Own := Place - (Pen + Indent + Line.X - Line.ColumnX);
        if Kind > 0 then
        begin
          { What follows ends there, or has its middle there. }
          Sum := 0;
          J := I + 8;
          while (J < Ends) and (Para.Text[Line.Start + J + 1] <> #9) do
          begin
            if (Kind = 3) and (Para.Text[Line.Start + J + 1] = '.') then Break;
            Inc(Sum, UnitWidth(Para, Line.Start + J, Line.Page));
            Inc(J, Para.UnitsAt(Line.Start + J));
          end;
          if Kind = 2 then
            Sum := Sum div 2;
          Own := Max(0, Own - Sum);
        end;
      end;
      Natural[I] := Own;
      { What is before a tab keeps its place. }
      Blanks := 0;
      Letters := 0;
    end
    else
    begin
      Natural[I] := UnitWidth(Para, Line.Start + I, Line.Page);
      if I < Ends then
      begin
        if IsBlank(Para.Text[Line.Start + I + 1]) then
          Inc(Blanks);
        if Natural[I] > 0 then
          Inc(Letters);
      end;
    end;
    if I < Ends then
      Inc(Pen, Natural[I]);
    Inc(I, Para.UnitsAt(Line.Start + I));
  end;
  Extra := Room - Pen;
  IsLoose := Line.IsLast or ((N > 0) and (Para.Text[Line.Finish] = #10));
  Shrink := 0;
  if Extra < 0 then
  begin
    { Too much for the line: the blanks give way first, then all letters. }
    Shrink := 0;
    if Blanks > 0 then
    begin
      for I := 0 to Ends - 1 do
        if IsBlank(Para.Text[Line.Start + I + 1]) then
          Inc(Shrink, Natural[I] div 2);
      Shrink := Min(Shrink, -Extra);
      Sum := Shrink;
      J := Blanks;
      for I := 0 to Ends - 1 do
        if IsBlank(Para.Text[Line.Start + I + 1]) and (J > 0) then
        begin
          Own := Min(Sum div J, Natural[I]);
          Dec(Natural[I], Own);
          Dec(Sum, Own);
          Dec(J);
        end;
    end;
    Extra := Min(0, Extra + Shrink);
    if (Extra < 0) and (Letters > 1) then
      for I := 0 to Ends - 1 do
        if (Natural[I] > 0) and (Letters > 0) and (Para.Text[Line.Start + I + 1] >= ' ') then
        begin
          Own := -Extra div Letters;
          Own := Min(Own, Natural[I] div 2);
          Dec(Natural[I], Own);
          Inc(Extra, Own);
          Dec(Letters);
        end;
    Extra := 0;
  end
  else
    case Look.Align of
      haRight:
        begin
          Inc(Indent, Extra);
          if Line.IsFirst then Inc(Line.HeadX, Extra);
        end;
      haCenter:
        begin
          Inc(Indent, Extra div 2);
          if Line.IsFirst then Inc(Line.HeadX, Extra div 2);
        end;
      haJustify, haDistribute, haSplit:
        if (Look.Align <> haJustify) or not IsLoose then
        begin
          if (Look.Align = haDistribute) or (Blanks = 0) then
          begin
            { The last letter has nothing behind it. }
            Dec(Letters);
            for I := 0 to Ends - 1 do
              if (Natural[I] > 0) and (Letters > 0) and
                (Para.Text[Line.Start + I + 1] <> #9) then
              begin
                Own := Extra div Letters;
                Inc(Natural[I], Own);
                Dec(Extra, Own);
                Dec(Letters);
              end;
          end
          else
          begin
            J := 0;
            for I := Ends - 1 downto 0 do
            begin
              if Para.Text[Line.Start + I + 1] = #9 then Break;
              if Para.Text[Line.Start + I + 1] = ' ' then
                Inc(J);
            end;
            for I := Ends - 1 downto 0 do
              if (J > 0) and (Para.Text[Line.Start + I + 1] = ' ') then
              begin
                Own := Extra div J;
                Inc(Natural[I], Own);
                Dec(Extra, Own);
                Dec(J);
              end;
          end;
        end;
    end;
  Pen := Indent;
  I := 0;
  while I < N do
  begin
    { All units of a control stand at its left end. }
    for J := I to Min(N, I + Para.UnitsAt(Line.Start + I)) - 1 do
      Line.Places[J] := Pen;
    Inc(Pen, Natural[I]);
    Inc(I, Para.UnitsAt(Line.Start + I));
  end;
  Line.Places[N] := Pen;
end;

function THwpLayout.OuterHeight(Control: THwpObject): Integer;
var
  Box: THwpObjectBox;
begin
  if (Control is THwpTable) or (Control.Caption <> nil) then
  begin
    Box := MakeObject(Control, 1);
    Result := Box.Height;
    Box.Free;
  end
  else
    Result := Control.Height + Control.Margins[2] + Control.Margins[3];
end;

{ Lines of a paragraph }

function IsClosing(Code: LongWord): Boolean;
begin
  case Code of
    Ord('!'), Ord(')'), Ord(','), Ord('.'), Ord(':'), Ord(';'), Ord('?'), Ord(']'), Ord('}'),
    Ord('%'), Ord(''''), Ord('"'), $B0, $2019, $201D, $2030, $2032, $2033, $2103, $3001, $3002,
    $3009, $300B, $300D, $300F, $3011, $3015, $FF01, $FF09, $FF0C, $FF0E, $FF1A, $FF1B, $FF1F,
    $FF3D, $FF5D, $FF05, $FFE0: Result := True;
  else
    Result := False;
  end;
end;

function IsOpening(Code: LongWord): Boolean;
begin
  case Code of
    Ord('$'), Ord('('), Ord('['), Ord('{'), Ord('\'), $2018, $201C, $3008, $300A, $300C, $300E,
    $3010, $3014, $FF04, $FF08, $FF3B, $FF5B, $FFE1, $FFE5, $FFE6: Result := True;
  else
    Result := False;
  end;
end;

function IsHangul(Code: LongWord): Boolean;
begin
  Result := ((Code >= $AC00) and (Code <= $D7A3)) or ((Code >= $3131) and (Code <= $318E)) or
    ((Code >= $1100) and (Code <= $11FF));
end;

function IsIdeograph(Code: LongWord): Boolean;
begin
  Result := ((Code >= $2E80) and (Code < $AC00) and not IsHangul(Code)) or
    ((Code >= $F900) and (Code < $FB00)) or ((Code >= $FF00) and (Code < $FFF0)) or
    ((Code >= $20000) and (Code < $30000));
end;

{ Whether a line may end between two letters }
function MayBreak(A, B: LongWord; const Look: THwpParaLook): Boolean;
begin
  if B = 32 then Exit(False);
  if (A = 32) or (A = 9) then Exit(True);
  if (A = $A0) or (B = $A0) or (A = $2007) or (B = $2007) then Exit(False);
  if IsClosing(B) or IsOpening(A) then Exit(False);
  if (A < 32) or (B < 32) then Exit(True);
  if IsIdeograph(A) or IsIdeograph(B) then Exit(True);
  if IsHangul(A) or IsHangul(B) then
    { Hangul breaks between words or between any letters. }
    Exit(Look.Attr1 and $80 <> 0);
  if A = Ord('-') then Exit(True);
  Result := Look.Attr1 shr 5 and 3 = 2;
end;

procedure MeasureUnits(L: THwpLayout; Para: THwpPara; Info: THwpParaInfo; Page: Integer);
var
  I, N: Integer;
begin
  if Info.Widths <> nil then Exit;
  N := Length(Para.Text);
  SetLength(Info.Widths, N + 1);
  I := 0;
  while I < N do
  begin
    if Para.Text[I + 1] <> #9 then
      Info.Widths[I] := L.UnitWidth(Para, I, Page);
    Inc(I, Para.UnitsAt(I));
  end;
end;

{ Finds the end of the line that begins at Start }
function BreakLine(L: THwpLayout; Para: THwpPara; Info: THwpParaInfo; const Look: THwpParaLook;
  Start, Room, TabStart, Page: Integer): Integer;
var
  I, N, Pen, Last, Blanks, Own, Place, Condense, WordEnd: Integer;
  Before, Code: LongWord;
  Def: THwpTabDef;
  Kind: Byte;
begin
  N := Length(Para.Text);
  MeasureUnits(L, Para, Info, Page);
  if Look.TabDef < Length(L.Document.TabDefs) then
    Def := L.Document.TabDefs[Look.TabDef]
  else
  begin
    Def.Attr := 0;
    Def.Tabs := nil;
  end;
  Condense := Min(75, Look.Attr1 shr 9 and $7F);
  Pen := 0;
  WordEnd := 0;
  Last := -1;
  Blanks := 0;
  Before := 0;
  I := Start;
  while I < N do
  begin
    Code := CodeAt(Para.Text, I);
    if Code = 10 then Exit(I + 1);
    if (Before > 0) and MayBreak(Before, Code, Look) then
      Last := I;
    Own := Info.Widths[I];
    if Code = 9 then
    begin
      NextTab(Def, Pen + TabStart, TabStart + Room, Place, Kind);
      Own := 0;
      if Kind = 0 then
        Own := Place - Pen - TabStart;
    end;
    if Code = 32 then
    begin
      { Blanks at the start of the line stay as wide as they are. }
      if Before > 0 then
      begin
        if Before <> 32 then
          WordEnd := Pen;
        Inc(Blanks, Own);
      end;
    end
    { Blanks shrink to take in more of a word, but no word begins on a line that is full. }
    else if (Own > 0) and (I > Start) and (Pen + Own > Room) and
      ((Pen + Own > Room + Blanks * Condense div 100) or (Before = 32) and (WordEnd >= Room)) then
    begin
      if Last > Start then Exit(Last);
      Exit(I);
    end;
    Inc(Pen, Own);
    { Controls that show nothing stand between the letters as if they were not there. }
    if (Code >= 32) or (Own > 0) or (Code = 9) then
      Before := Code;
    Inc(I, Para.UnitsAt(I));
  end;
  Result := N;
end;

{ The height of a line and what comes behind it }
procedure SizeLine(L: THwpLayout; Para: THwpPara; const Look: THwpParaLook; Finish: Integer;
  var Line: THwpLine);
var
  I, Run, Above, Below, Size, Own, Font: Integer;
  Control: THwpControl;
begin
  Above := 0;
  Below := 0;
  Font := 0;
  { The end of the paragraph counts as a letter only when there is no other one. }
  Run := Para.RunAt(Line.Start);
  repeat
    if (Run < 0) or (Run > High(Para.Runs)) then Break;
    Size := L.Document.Look(Para.Runs[Run].Look).Height;
    Font := Max(Font, Size);
    Inc(Run);
  until (Run > High(Para.Runs)) or (Para.Runs[Run].Start >= Finish);
  if Font = 0 then
    Font := 1000;
  Above := Round(Font * 0.85);
  Below := Font - Above;
  if Length(Para.Controls) > 0 then
  begin
    I := Line.Start;
    while I < Finish do
    begin
      if Para.Text[I + 1] < ' ' then
      begin
        Control := Para.ControlAt(I);
        if (Control is THwpObject) and THwpObject(Control).IsLetter then
        begin
          Size := L.OuterHeight(THwpObject(Control));
          Own := Round(Size * 0.85);
          if (Control is THwpEquation) and (THwpEquation(Control).Baseline > 0) then
            Own := Size * THwpEquation(Control).Baseline div 100;
          Above := Max(Above, Own);
          Below := Max(Below, Size - Own);
        end;
      end;
      Inc(I, Para.UnitsAt(I));
    end;
  end;
  Line.Height := Above + Below;
  Line.TextHeight := Line.Height;
  Line.Baseline := Above;
  case Look.Attr1 shr 20 and 3 of
    1: Line.Baseline := 0;
    2: Line.Baseline := Line.Height div 2;
    3: Line.Baseline := Line.Height;
  end;
  case Look.SpacingKind of
    hsPercent: Line.Spacing := Font * (Look.SpacingValue - 100) div 100;
    hsFixed: Line.Spacing := Look.SpacingValue div 2 - Line.Height;
    hsBetween: Line.Spacing := Look.SpacingValue div 2;
    hsMinimum: Line.Spacing := Max(0, Look.SpacingValue div 2 - Line.Height);
  end;
end;

procedure IndentOf(L: THwpLayout; Para: THwpPara; const Look: THwpParaLook; IsFirst: Boolean;
  out Indent: Integer);
var
  Head: Integer;
begin
  L.HeadOf(Para, Head);
  if IsFirst then
    Indent := Max(0, Look.Indent div 2) + Head
  else if Look.Indent < 0 then
    Indent := -Look.Indent div 2
  else if (Head > 0) and (THwpParaInfo(Para.Layout).HeadLevel.Attr and 8 <> 0) then
    Indent := Head
  else
    Indent := 0;
end;

function HwpLineEnd(Layout: THwpLayout; Para: THwpPara; Start, Room: Integer): Integer;
var
  Look: THwpParaLook;
  Indent: Integer;
begin
  Look := Layout.Document.ParaLook(Para.Look);
  IndentOf(Layout, Para, Look, Start = 0, Indent);
  Result := BreakLine(Layout, Para, THwpParaInfo(Layout.InfoOf(Para)), Look, Start, Room - Indent,
    Look.Left div 2 + Indent, 1);
end;

function THwpLayout.MakeFrame(List: THwpList; Width, Page: Integer): THwpFrame;
var
  Flow: THwpFlow;
  I: Integer;
begin
  Result := THwpFrame.Create;
  Result.List := List;
  Result.Width := Width;
  Result.Version := List.Version;
  Flow := THwpFlow.Create(Self, Result);
  try
    Flow.Width := Width;
    Flow.Page := Page;
    Flow.FlowList(List);
  finally
    Flow.Free;
  end;
  for I := 0 to Result.Count - 1 do
    if (Result[I] is THwpLineBox) or (Result[I] is THwpObjectBox) and (Result[I].Layer = 0) then
      Result.Height := Max(Result.Height, Result[I].Y + Result[I].Height);
  Result.Sort;
end;

{ Where the text of a drawing is in its object }
procedure BoundsOf(Drawing: THwpDrawing; out X, Y, Width, Height: Integer);
var
  I: Integer;
  PX, PY, X1, Y1, X2, Y2: Double;
begin
  X1 := MaxDouble;
  Y1 := MaxDouble;
  X2 := -MaxDouble;
  Y2 := -MaxDouble;
  for I := 0 to 3 do
  begin
    PX := (I and 1) * Drawing.OwnWidth;
    PY := (I shr 1) * Drawing.OwnHeight;
    X1 := Min(X1, Drawing.Matrix[0] * PX + Drawing.Matrix[1] * PY + Drawing.Matrix[2]);
    X2 := Max(X2, Drawing.Matrix[0] * PX + Drawing.Matrix[1] * PY + Drawing.Matrix[2]);
    Y1 := Min(Y1, Drawing.Matrix[3] * PX + Drawing.Matrix[4] * PY + Drawing.Matrix[5]);
    Y2 := Max(Y2, Drawing.Matrix[3] * PX + Drawing.Matrix[4] * PY + Drawing.Matrix[5]);
  end;
  X := Round(EnsureRange(X1, -1E8, 1E8));
  Y := Round(EnsureRange(Y1, -1E8, 1E8));
  Width := Round(EnsureRange(X2 - X1, 0, 1E8));
  Height := Round(EnsureRange(Y2 - Y1, 0, 1E8));
end;

function THwpLayout.MakeObject(Control: THwpObject; Page: Integer): THwpObjectBox;

  procedure MakeTable(Box: THwpTableBox);
  var
    Table: THwpTable;
    Cell: THwpCell;
    Frame: THwpFrame;
    Xs, Rows, Declared, Ys: THwpInts;
    Grows: Boolean;
    I, J, Need, Room, Gap: Integer;
  begin
    Table := THwpTable(Control);
    Box.OwnsFrames := not FKeepsFrames;
    Xs := Table.ColumnPlaces;
    Rows := Table.RowHeights;
    { Hancom Office has told how high all rows are together. When the cells agree with it they are
      right, though what is in them may seem to need a little more. }
    J := 0;
    for I := 0 to High(Rows) do
      Inc(J, Rows[I]);
    Grows := Table.Touched or not FUsesLines or (Abs(J - Table.Height) > 300 + Table.Height div 100);
    Declared := Copy(Rows);
    SetLength(Box.Parts, Length(Table.Cells));
    for I := 0 to High(Table.Cells) do
    begin
      Cell := Table.Cells[I];
      J := EnsureRange(Cell.Col, 0, High(Xs));
      Box.Parts[I].Cell := Cell;
      Box.Parts[I].X := Xs[J];
      Box.Parts[I].Width := Xs[EnsureRange(Cell.Col + Cell.ColSpan, 0, High(Xs))] - Xs[J];
      Room := Box.Parts[I].Width - Table.CellMargin(Cell, 0) - Table.CellMargin(Cell, 1);
      if Cell.IsUpright then
        Room := Cell.Height - Table.CellMargin(Cell, 2) - Table.CellMargin(Cell, 3);
      Room := Max(Room, 200);
      Frame := nil;
      if FKeepsFrames then
        Frame := THwpFrame(Cell.Layout);
      if (Frame = nil) or (Frame.Version <> Cell.List.Version) or (Frame.Width <> Room) then
      begin
        Frame := MakeFrame(Cell.List, Room, Page);
        if FKeepsFrames then
        begin
          Cell.Layout.Free;
          Cell.Layout := Frame;
        end;
      end;
      Box.Parts[I].Frame := Frame;
      { A row grows with what is in it. }
      if (Cell.RowSpan = 1) and (Cell.Row >= 0) and (Cell.Row <= High(Rows)) and
        not Cell.IsUpright then
      begin
        Need := Frame.Height + Table.CellMargin(Cell, 2) + Table.CellMargin(Cell, 3);
        Rows[Cell.Row] := Max(Rows[Cell.Row], Need);
      end;
    end;
    for I := 0 to High(Table.Cells) do
    begin
      Cell := Table.Cells[I];
      if (Cell.RowSpan < 2) or Cell.IsUpright then Continue;
      Need := Box.Parts[I].Frame.Height + Table.CellMargin(Cell, 2) + Table.CellMargin(Cell, 3);
      for J := Cell.Row to Min(Cell.Row + Cell.RowSpan - 1, High(Rows)) do
        Dec(Need, Rows[J]);
      if Need > 0 then
        Inc(Rows[Min(Cell.Row + Cell.RowSpan - 1, High(Rows))], Need);
    end;
    SetLength(Ys, Length(Rows) + 1);
    if not Grows then
    begin
      Need := 0;
      for I := 0 to High(Rows) do
        Inc(Need, Rows[I]);
      if Need - J < 3000 + J div 20 then
        Rows := Declared;
    end;
    for I := 0 to High(Rows) do
      Ys[I + 1] := Ys[I] + Rows[I];
    Gap := Table.CellSpacing;
    for I := 0 to High(Table.Cells) do
    begin
      Cell := Table.Cells[I];
      with Box.Parts[I] do
      begin
        J := EnsureRange(Cell.Row, 0, High(Ys));
        Y := Ys[J];
        Height := Ys[EnsureRange(Cell.Row + Cell.RowSpan, 0, High(Ys))] - Y;
        if Gap <> 0 then
        begin
          Inc(X, Gap * (Cell.Col + 1));
          Inc(Y, Gap * (Cell.Row + 1));
          Inc(Width, Gap * (Cell.ColSpan - 1));
          Inc(Height, Gap * (Cell.RowSpan - 1));
        end;
        TextX := X + Table.CellMargin(Cell, 0);
        TextY := Y + Table.CellMargin(Cell, 2);
        From := 0;
        Till := Frame.Height;
        Room := Height - Table.CellMargin(Cell, 2) - Table.CellMargin(Cell, 3) - Frame.Height;
        if Room > 0 then
          case Cell.VertAlign of
            1: Inc(TextY, Room div 2);
            2: Inc(TextY, Room);
          end;
      end;
    end;
    Box.InnerWidth := Xs[High(Xs)] + Gap * (Table.ColCount + 1);
    Box.InnerHeight := Ys[High(Ys)] + Gap * (Table.RowCount + 1);
  end;

  procedure AddTexts(Box: THwpShapeBox; Drawing: THwpDrawing);
  var
    I, Room: Integer;
    Part: THwpTextPart;
  begin
    if (Drawing.Text <> nil) and (Drawing.Text.Count > 0) then
    begin
      Part.Drawing := Drawing;
      BoundsOf(Drawing, Part.X, Part.Y, Part.Width, Part.Height);
      Inc(Part.X, Drawing.TextMargins[0]);
      Inc(Part.Y, Drawing.TextMargins[2]);
      Dec(Part.Width, Drawing.TextMargins[0] + Drawing.TextMargins[1]);
      Dec(Part.Height, Drawing.TextMargins[2] + Drawing.TextMargins[3]);
      Part.Frame := MakeFrame(Drawing.Text, Max(Part.Width, 200), Page);
      Part.TextY := Part.Y;
      Room := Part.Height - Part.Frame.Height;
      if Room > 0 then
        case Drawing.TextAlign of
          1: Inc(Part.TextY, Room div 2);
          2: Inc(Part.TextY, Room);
        end;
      SetLength(Box.Texts, Length(Box.Texts) + 1);
      Box.Texts[High(Box.Texts)] := Part;
    end;
    for I := 0 to High(Drawing.Items) do
      AddTexts(Box, Drawing.Items[I]);
  end;

var
  Caption: THwpCaption;
  Size: Integer;
begin
  if Control is THwpTable then
    Result := THwpTableBox.Create
  else if Control is THwpShape then
    Result := THwpShapeBox.Create
  else
    Result := THwpObjectBox.Create;
  Result.Control := Control;
  Result.Page := Page;
  Result.Order := Control.ZOrder;
  Result.InnerX := Control.Margins[0];
  Result.InnerY := Control.Margins[2];
  Result.InnerWidth := Control.Width;
  Result.InnerHeight := Control.Height;
  if Control is THwpTable then
    MakeTable(THwpTableBox(Result))
  else if (Control is THwpShape) and (THwpShape(Control).Drawing <> nil) then
    AddTexts(THwpShapeBox(Result), THwpShape(Control).Drawing);
  Result.Width := Result.InnerWidth + Control.Margins[0] + Control.Margins[1];
  Result.Height := Result.InnerHeight + Control.Margins[2] + Control.Margins[3];
  Caption := Control.Caption;
  if Caption = nil then Exit;
  Size := Result.InnerWidth;
  if Caption.Side < 2 then
    Size := Caption.Width;
  Result.Caption := MakeFrame(Caption.List, Max(Size, 200), Page);
  Result.CaptionX := Result.InnerX;
  Result.CaptionY := Result.InnerY;
  case Caption.Side of
    0:
      begin
        Inc(Result.InnerX, Size + Caption.Gap);
        Inc(Result.Width, Size + Caption.Gap);
      end;
    1:
      begin
        Result.CaptionX := Result.InnerX + Result.InnerWidth + Caption.Gap;
        Inc(Result.Width, Size + Caption.Gap);
      end;
    2:
      begin
        Inc(Result.InnerY, Result.Caption.Height + Caption.Gap);
        Inc(Result.Height, Result.Caption.Height + Caption.Gap);
      end;
    3:
      begin
        Result.CaptionY := Result.InnerY + Result.InnerHeight + Caption.Gap;
        Inc(Result.Height, Result.Caption.Height + Caption.Gap);
      end;
  end;
end;

{ Puts the objects of a line into it }
procedure THwpLayout.FillLine(Line: THwpLineBox);
var
  I, Above: Integer;
  Control: THwpControl;
  Box: THwpObjectBox;
begin
  if Length(Line.Para.Controls) = 0 then Exit;
  I := Line.Start;
  while I < Line.Finish do
  begin
    if Line.Para.Text[I + 1] < ' ' then
    begin
      Control := Line.Para.ControlAt(I);
      if (Control is THwpObject) and THwpObject(Control).IsLetter then
      begin
        Measure(Line);
        Box := MakeObject(THwpObject(Control), Line.Page);
        Above := Round(Box.Height * 0.85);
        if (Control is THwpEquation) and (THwpEquation(Control).Baseline > 0) then
          Above := Box.Height * THwpEquation(Control).Baseline div 100;
        Box.X := Line.Places[I - Line.Start];
        Box.Y := Line.BaseOf(Above, Box.Height - Above) - Above;
        SetLength(Line.Items, Length(Line.Items) + 1);
        Line.Items[High(Line.Items)] := Box;
      end;
    end;
    Inc(I, Line.Para.UnitsAt(I));
  end;
end;

procedure THwpLayout.Update;
var
  Flow: THwpPageFlow;
  I: Integer;
begin
  Clear;
  CountNumbers;
  Flow := THwpPageFlow.Create(Self);
  try
    for I := 0 to High(FDocument.Sections) do
      Flow.DoSection(I);
  finally
    Flow.Free;
  end;
end;

{ THwpFlow }

constructor THwpFlow.Create(ALayout: THwpLayout; AFrame: THwpFrame);
begin
  inherited Create;
  L := ALayout;
  Frame := AFrame;
  Height := Endless;
  Trusted := L.FUsesLines;
  LastY := -Endless;
  Owed := -Endless;
  IsFresh := True;
  IsStart := True;
end;

procedure THwpFlow.NextColumn;
begin
end;

procedure THwpFlow.NextPage;
begin
end;

function THwpFlow.CanMove: Boolean;
begin
  Result := False;
end;

procedure THwpFlow.ColumnsChange(Para: THwpPara);
begin
end;

procedure THwpFlow.Controls(Para: THwpPara; Start, Finish: Integer);
begin
end;

function THwpFlow.NeedOf(Para: THwpPara; Start, Finish: Integer): Integer;
begin
  Result := 0;
end;

procedure THwpFlow.Area(Rel: Integer; Upright: Boolean; out Start, Size: Integer);
begin
  if Upright then
  begin
    Start := Top;
    Size := 0;
  end
  else
  begin
    Start := Left;
    Size := Width;
  end;
end;

{ Some programs write lines that are all in one place, or none at all. Such lines tell nothing. }
function HasPlaces(List: THwpList): Boolean;
var
  I, Last: Integer;
begin
  Result := True;
  Last := -1;
  for I := 0 to List.Count - 1 do
  begin
    if Length(List[I].Lines) = 0 then Continue;
    if (List[I].Lines[0].Y = 0) and (List[I].Lines[0].Height > 0) and (Last >= 0) and
      (List[I].Breaks = 0) and (List[Last].Lines[High(List[Last].Lines)].Y = 0) then
      Exit(False);
    Last := I;
    if I > 50 then Break;
  end;
end;

procedure THwpFlow.FlowList(List: THwpList);
var
  I: Integer;
begin
  TakesLines := L.FUsesLines and HasPlaces(List);
  Trusted := Trusted and TakesLines;
  for I := 0 to List.Count - 1 do
    FlowPara(List[I]);
  EndGround(False);
end;

procedure THwpFlow.EndGround(IsOpen: Boolean);
begin
  if Ground <> nil then
    Ground.OpenBelow := IsOpen;
  Ground := nil;
end;

procedure THwpFlow.GrowGround(Para: THwpPara; const Look: THwpParaLook; Y, AHeight: Integer);
var
  Fill: THwpBorderFill;
  I, X, W: Integer;
  IsSeen: Boolean;
begin
  IsSeen := False;
  if Look.BorderFill > 0 then
  begin
    Fill := L.Document.BorderFill(Look.BorderFill);
    IsSeen := Fill.Fill.Kinds <> 0;
    for I := 0 to 3 do
      if Fill.Sides[I].Kind <> 0 then
        IsSeen := True;
  end;
  if not IsSeen then
  begin
    EndGround(False);
    Exit;
  end;
  X := Left + Look.Left div 2 - Look.BorderOffsets[0];
  W := Width - Look.Left div 2 - Look.Right div 2 + Look.BorderOffsets[0] + Look.BorderOffsets[1];
  if (Ground = nil) or (Ground.BorderFill <> Look.BorderFill) or (Ground.X <> X) or
    (Ground.Width <> W) or (Top + Y < Ground.Y) then
  begin
    EndGround(False);
    Ground := THwpGroundBox.Create;
    Ground.BorderFill := Look.BorderFill;
    Ground.X := X;
    Ground.Width := W;
    Ground.Y := Top + Y - Look.BorderOffsets[2];
    Frame.Add(Ground);
  end;
  Ground.Height := Top + Y + AHeight + Look.BorderOffsets[3] - Ground.Y;
end;

procedure THwpFlow.SetLayer(Box: THwpObjectBox);
begin
  case Box.Control.Wrap of
    hwBehind: Box.Layer := -1;
    hwInFront: Box.Layer := 1;
  else
    Box.Layer := 0;
  end;
end;

procedure THwpFlow.AddHole(Box: THwpObjectBox; IsWide: Boolean);
var
  Hole: THwpHole;
begin
  Hole.X := Box.X - Left;
  Hole.Y := Box.Y - Top;
  Hole.Width := Box.Width;
  Hole.Height := Box.Height;
  Hole.IsWide := IsWide;
  if (Hole.X >= Width) or (Hole.X + Hole.Width <= 0) then Exit;
  SetLength(Holes, Length(Holes) + 1);
  Holes[High(Holes)] := Hole;
end;

procedure THwpFlow.PlaceObject(Control: THwpObject; ParaTop: Integer);
var
  Box: THwpObjectBox;
  Start, Size: Integer;
begin
  if (Control is THwpTable) and (Control.VertRel = 2) and (Control.Wrap in [hwSquare, hwTopBottom])
    and CanMove then
  begin
    PlaceTable(THwpTable(Control), ParaTop);
    Exit;
  end;
  Box := L.MakeObject(Control, Page);
  SetLayer(Box);
  Area(Control.HorzRel, False, Start, Size);
  case Control.HorzAlign of
    1: Box.X := Start + (Size - Box.Width) div 2 + Control.OffsetX;
    2: Box.X := Start + Size - Box.Width - Control.OffsetX;
    3: if Odd(Page) then Box.X := Start + Control.OffsetX
      else Box.X := Start + Size - Box.Width - Control.OffsetX;
    4: if Odd(Page) then Box.X := Start + Size - Box.Width - Control.OffsetX
      else Box.X := Start + Control.OffsetX;
  else
    Box.X := Start + Control.OffsetX;
  end;
  if Control.VertRel = 2 then
  begin
    Box.Y := Top + ParaTop + Control.OffsetY;
    { What does not fit goes up as far as it can. }
    if CanMove and (Control.Attr and $2000 <> 0) and (Box.Y + Box.Height > Top + Height) then
      Box.Y := Max(Top, Top + Height - Box.Height);
  end
  else
  begin
    Area(Control.VertRel, True, Start, Size);
    case Control.VertAlign of
      1: Box.Y := Start + (Size - Box.Height) div 2 + Control.OffsetY;
      2: Box.Y := Start + Size - Box.Height - Control.OffsetY;
    else
      Box.Y := Start + Control.OffsetY;
    end;
  end;
  Frame.Add(Box);
  if Control.Wrap in [hwSquare, hwTopBottom] then
    AddHole(Box, Control.Wrap = hwTopBottom);
end;

{ A table stands where it is, or goes on in the next column. }
procedure THwpFlow.PlaceTable(Table: THwpTable; ParaTop: Integer);
var
  Whole, Box: THwpTableBox;
  Tops, Used: THwpInts;
  { Rows that show again above, and their height }
  HeadRows, HeadHeight: Integer;
  Row, First, I, J, Y, Room, Above, Start, Size, Cut, Rest, Last, Limit: Integer;
  Part: THwpCellPart;
  CutsCells, CutsRows, IsPlaced: Boolean;
  Left_: THwpInts;

  procedure SetX(ABox: THwpTableBox);
  begin
    if Table.IsLetter then
    begin
      ABox.X := Left;
      Exit;
    end;
    Area(Table.HorzRel, False, Start, Size);
    case Table.HorzAlign of
      1: ABox.X := Start + (Size - ABox.Width) div 2 + Table.OffsetX;
      2, 4: ABox.X := Start + Size - ABox.Width - Table.OffsetX;
    else
      ABox.X := Start + Table.OffsetX;
    end;
  end;

  { Whether some text of the row at hand fits in this height }
  function Advances(ALimit: Integer): Boolean;
  var
    K, Gap: Integer;
  begin
    Result := False;
    for K := 0 to High(Whole.Parts) do
      with Whole.Parts[K] do
        if (Cell.Row = Row) and (Cell.RowSpan = 1) and (Frame.Height > Used[K]) then
        begin
          Gap := Table.CellMargin(Cell, 2) + Table.CellMargin(Cell, 3);
          if Frame.BreakAbove(Used[K], Used[K] + ALimit - Gap) > Used[K] then
            Exit(True);
        end;
  end;

begin
  Whole := THwpTableBox(L.MakeObject(Table, Page));
  SetLayer(Whole);
  Y := ParaTop;
  if not Table.IsLetter then
    Y := Max(0, ParaTop + Table.OffsetY);
  { Two tables of one paragraph stand below each other. }
  for I := 0 to High(Holes) do
    if Holes[I].IsWide and (Holes[I].Y < Y + Whole.Height) and (Holes[I].Y + Holes[I].Height > Y)
    then
      Y := Holes[I].Y + Holes[I].Height;
  CutsRows := Table.TableAttr and 3 <> 0;
  CutsCells := Table.TableAttr and 3 in [2, 3];
  { What no page can hold is cut in any case. }
  if Whole.Height > Height then
  begin
    CutsRows := True;
    CutsCells := True;
  end;
  { The rows as they are together, by the edges of the cells }
  SetLength(Tops, Table.RowCount + 1);
  for I := 0 to Table.RowCount do
    Tops[I] := -1;
  for I := 0 to High(Whole.Parts) do
    with Whole.Parts[I] do
    begin
      if (Cell.Row >= 0) and (Cell.Row <= Table.RowCount) then
        Tops[Cell.Row] := Y;
      if (Cell.Row + Cell.RowSpan <= Table.RowCount) and (Tops[Cell.Row + Cell.RowSpan] < 0) then
        Tops[Cell.Row + Cell.RowSpan] := Y + Height;
    end;
  if Table.RowCount > 0 then
    Tops[Table.RowCount] := Whole.InnerHeight;
  Tops[0] := 0;
  for I := 1 to Table.RowCount do
    if Tops[I] < 0 then
      Tops[I] := Tops[I - 1];
  { Whole when it fits, or when it would fit on a page of its own and must not be cut }
  if (Y + Whole.InnerHeight + Whole.InnerY <= Height + 60) or (Table.RowCount = 0) or
    (not CutsRows and (IsFresh or (Whole.Height <= Height))) then
  begin
    if (Y + Whole.InnerHeight + Whole.InnerY > Height + 60) and not IsFresh then
    begin
      NextColumn;
      HasMoved := True;
      Y := Cursor;
    end;
    SetX(Whole);
    Whole.Y := Top + Y;
    Whole.Page := Page;
    Frame.Add(Whole);
    AddHole(Whole, Table.Wrap = hwTopBottom);
    IsFresh := False;
    Exit;
  end;
  HeadRows := 0;
  if (Table.TableAttr and 4 <> 0) and (Table.RowCount > 1) then
  begin
    HeadRows := 1;
    for I := 0 to High(Table.Cells) do
      if (Table.Cells[I].Row = 0) then
        HeadRows := Max(HeadRows, Table.Cells[I].RowSpan);
    if HeadRows >= Table.RowCount then
      HeadRows := 0;
  end;
  HeadHeight := Tops[HeadRows];
  if HeadHeight > Height div 2 then
  begin
    HeadRows := 0;
    HeadHeight := 0;
  end;
  { How much of the text of each cell is placed, and how much height each row has left }
  SetLength(Used, Length(Whole.Parts));
  for I := 0 to High(Used) do
    Used[I] := 0;
  SetLength(Left_, Table.RowCount);
  for I := 0 to Table.RowCount - 1 do
    Left_[I] := Tops[I + 1] - Tops[I];
  Row := 0;
  IsPlaced := False;
  while Row < Table.RowCount do
  begin
    Above := Whole.InnerY;
    if IsPlaced then
      Above := HeadHeight;
    Room := Height - Y - Above;
    { Rows that fit }
    First := Row;
    Size := 0;
    while (Row < Table.RowCount) and (Size + Left_[Row] <= Room + 60) do
    begin
      Inc(Size, Left_[Row]);
      Inc(Row);
    end;
    Cut := 0;
    if (Row < Table.RowCount) and CutsCells then
    begin
      { A part of the next row, when some of its text fits }
      Limit := Room - Size;
      if Advances(Limit) then
        Cut := Limit;
      if Limit < 600 then
        Cut := 0;
    end;
    if (Row = First) and (Cut = 0) then
    begin
      if not IsFresh then
      begin
        NextColumn;
        HasMoved := True;
        Y := Cursor;
        Continue;
      end;
      { One row is higher than the column. }
      Cut := Max(Room, 600);
      if not CutsCells or (Left_[Row] <= Cut) or not Advances(Cut) then
      begin
        Size := Left_[Row];
        Cut := 0;
        Inc(Row);
      end;
    end;
    Box := THwpTableBox.Create;
    Box.Control := Table;
    Box.Page := Page;
    Box.Order := Whole.Order;
    Box.Layer := Whole.Layer;
    Box.OwnsFrames := Whole.OwnsFrames;
    Box.InnerX := Whole.InnerX;
    Box.InnerWidth := Whole.InnerWidth;
    Box.Width := Whole.Width;
    if not IsPlaced then
      Box.InnerY := Whole.InnerY;
    Box.InnerHeight := Size + Cut;
    if IsPlaced and (HeadRows > 0) and (First >= HeadRows) then
    begin
      Inc(Box.InnerHeight, HeadHeight);
      for I := 0 to High(Whole.Parts) do
        if Whole.Parts[I].Cell.Row < HeadRows then
        begin
          SetLength(Box.Parts, Length(Box.Parts) + 1);
          Box.Parts[High(Box.Parts)] := Whole.Parts[I];
          { It is not the owner of its frame. }
          Box.Parts[High(Box.Parts)].IsCutAbove := Box.OwnsFrames;
        end;
      Above := HeadHeight;
    end
    else
      Above := 0;
    { The rows of this part are First to Last, where Last may be cut. }
    Last := Row - 1;
    if Cut > 0 then
      Last := Row;
    for I := 0 to High(Whole.Parts) do
    begin
      Part := Whole.Parts[I];
      if (Part.Cell.Row > Last) or (Part.Cell.Row + Part.Cell.RowSpan - 1 < First) then Continue;
      Part.Y := Above;
      for J := First to Part.Cell.Row - 1 do
        Inc(Part.Y, Left_[J]);
      Part.Height := 0;
      for J := Max(First, Part.Cell.Row) to Min(Last, Part.Cell.Row + Part.Cell.RowSpan - 1) do
        if (J = Row) and (Cut > 0) then
          Inc(Part.Height, Cut)
        else
          Inc(Part.Height, Left_[J]);
      Part.IsCutAbove := (Part.Cell.Row < First) or (Used[I] > 0) or
        (IsPlaced and (Part.Cell.Row = First) and (Left_[First] < Tops[First + 1] - Tops[First]));
      Part.IsCutBelow := (Part.Cell.Row + Part.Cell.RowSpan - 1 > Last) or
        ((Cut > 0) and (Part.Cell.Row + Part.Cell.RowSpan - 1 = Row));
      Part.From := Used[I];
      Part.Till := Part.Frame.Height;
      if Part.IsCutBelow then
        Part.Till := Part.Frame.BreakAbove(Used[I], Used[I] + Part.Height -
          Table.CellMargin(Part.Cell, 2) - Table.CellMargin(Part.Cell, 3));
      if Part.IsCutAbove or Part.IsCutBelow then
      begin
        { Each part of a cell that is cut has its text in the middle of its own. }
        Part.TextY := Part.Y + Table.CellMargin(Part.Cell, 2);
        Room := Part.Height - Table.CellMargin(Part.Cell, 2) - Table.CellMargin(Part.Cell, 3) -
          (Part.Till - Part.From);
        if (Room > 0) and (Part.Till > Part.From) then
          case Part.Cell.VertAlign of
            1: Inc(Part.TextY, Room div 2);
            2: Inc(Part.TextY, Room);
          end;
      end
      else
        Part.TextY := Part.Y + Whole.Parts[I].TextY - Whole.Parts[I].Y;
      Used[I] := Part.Till;
      SetLength(Box.Parts, Length(Box.Parts) + 1);
      Box.Parts[High(Box.Parts)] := Part;
    end;
    if Cut > 0 then
    begin
      { What is left of the row holds what is left of its text. }
      Rest := 0;
      for I := 0 to High(Whole.Parts) do
        with Whole.Parts[I] do
          if (Cell.Row = Row) and (Cell.RowSpan = 1) and (Frame.Height > Used[I]) then
            Rest := Max(Rest, Frame.Height - Used[I] + Table.CellMargin(Cell, 2) +
              Table.CellMargin(Cell, 3));
      Left_[Row] := Max(Rest, Left_[Row] - Cut);
    end;
    Box.Height := Box.InnerY + Box.InnerHeight;
    if Row >= Table.RowCount then
      Inc(Box.Height, Table.Margins[3]);
    if not IsPlaced and (Whole.Caption <> nil) and (Table.Caption.Side = 2) or
      (Row >= Table.RowCount) and (Whole.Caption <> nil) and (Table.Caption.Side <> 2) then
    begin
      Box.Caption := Whole.Caption;
      Whole.Caption := nil;
      Box.CaptionX := Whole.CaptionX;
      Box.CaptionY := Whole.InnerY - Box.Caption.Height - Table.Caption.Gap;
      if Table.Caption.Side = 3 then
      begin
        Box.CaptionY := Box.InnerY + Box.InnerHeight + Table.Caption.Gap;
        Inc(Box.Height, Box.Caption.Height + Table.Caption.Gap);
      end;
    end;
    SetX(Box);
    Box.Y := Top + Y;
    Frame.Add(Box);
    AddHole(Box, Table.Wrap = hwTopBottom);
    IsFresh := False;
    IsPlaced := True;
    if Row < Table.RowCount then
    begin
      NextColumn;
      HasMoved := True;
      Y := Cursor;
    end;
  end;
  if Table.IsLetter then
    Cursor := Y + Box.Height;
  { The parts have the frames now. }
  Whole.OwnsFrames := False;
  Whole.Free;
end;

procedure THwpFlow.SpansAt(var Y: Integer; AHeight, X, AWidth: Integer; out Spans: THwpSpans);
const
  Narrowest = 2000;
var
  I, J: Integer;
  Again: Boolean;
  Hole: THwpHole;
  Rest: THwpSpans;
begin
  repeat
    Again := False;
    SetLength(Spans, 1);
    Spans[0].X := X;
    Spans[0].Width := AWidth;
    for I := 0 to High(Holes) do
    begin
      Hole := Holes[I];
      if (Hole.Y >= Y + AHeight) or (Hole.Y + Hole.Height <= Y) then Continue;
      if Hole.IsWide then
      begin
        Y := Hole.Y + Hole.Height;
        Again := True;
        Break;
      end;
      Rest := nil;
      for J := 0 to High(Spans) do
      begin
        if (Hole.X >= Spans[J].X + Spans[J].Width) or (Hole.X + Hole.Width <= Spans[J].X) then
        begin
          SetLength(Rest, Length(Rest) + 1);
          Rest[High(Rest)] := Spans[J];
          Continue;
        end;
        if Hole.X - Spans[J].X >= Narrowest then
        begin
          SetLength(Rest, Length(Rest) + 1);
          Rest[High(Rest)].X := Spans[J].X;
          Rest[High(Rest)].Width := Hole.X - Spans[J].X;
        end;
        if Spans[J].X + Spans[J].Width - Hole.X - Hole.Width >= Narrowest then
        begin
          SetLength(Rest, Length(Rest) + 1);
          Rest[High(Rest)].X := Hole.X + Hole.Width;
          Rest[High(Rest)].Width := Spans[J].X + Spans[J].Width - Hole.X - Hole.Width;
        end;
      end;
      Spans := Rest;
      if Spans = nil then
      begin
        Y := Hole.Y + Hole.Height;
        Again := True;
        Break;
      end;
    end;
  until not Again;
end;

function THwpFlow.AddLine(Para: THwpPara; const Line: THwpLine; Finish, Y: Integer): THwpLineBox;
begin
  Result := THwpLineBox.Create;
  Result.Para := Para;
  Result.Start := Line.Start;
  Result.Finish := Finish;
  Result.X := Left + Line.X;
  Result.Y := Top + Y;
  Result.Width := Line.Width;
  Result.Height := Line.Height;
  Result.Baseline := Line.Baseline;
  Result.Rests := L.Document.ParaLook(Para.Look).Attr1 shr 20 and 3;
  Result.Full := Line.Height + Line.Spacing;
  Result.ColumnX := Left;
  Result.Page := Page;
  Result.IsFirst := Line.Start = 0;
  Result.IsLast := Finish >= Length(Para.Text);
  Frame.Add(Result);
  L.FillLine(Result);
  IsFresh := False;
  LineEnd := Y + Line.Height;
  Controls(Para, Result.Start, Finish + Ord(Result.IsLast));
end;

{ Whether a line of the file has far more in it than it can hold }
function Overflows(L: THwpLayout; Para: THwpPara; Info: THwpParaInfo; Page: Integer): Boolean;
var
  I, J, Finish, Sum: Integer;
begin
  Result := False;
  for I := 0 to High(Para.Lines) do
  begin
    Finish := Length(Para.Text);
    if I < High(Para.Lines) then
      Finish := Min(Finish, Para.Lines[I + 1].Start);
    { Nothing is wider than two of its sizes. }
    if (Finish - Para.Lines[I].Start) < Para.Lines[I].Width div 1300 then Continue;
    MeasureUnits(L, Para, Info, Page);
    Sum := 0;
    for J := Para.Lines[I].Start to Finish - 1 do
      Inc(Sum, Info.Widths[J]);
    if Sum > Para.Lines[I].Width * 8 div 5 then
      Exit(True);
  end;
end;

{ A table that stands among the letters but is higher than a page goes over the pages like any
  other. The place behind it is the cursor then. }
function THwpFlow.PlaceTallTable(Para: THwpPara; Start, Finish, Y: Integer): Boolean;
var
  I: Integer;
  Control: THwpControl;
begin
  Result := False;
  I := Start;
  while I < Finish do
  begin
    if Para.Text[I + 1] < ' ' then
    begin
      Control := Para.ControlAt(I);
      if (Control is THwpTable) and THwpTable(Control).IsLetter then
      begin
        if L.OuterHeight(THwpTable(Control)) <= Height then Exit(False);
        PlaceTable(THwpTable(Control), Y);
        HasMoved := False;
        Holes := nil;
        Controls(Para, Start, Finish);
        Exit(True);
      end;
    end;
    Inc(I, Para.UnitsAt(I));
  end;
end;

{ The height of the highest object among the letters }
function NeedOfObjects(L: THwpLayout; Para: THwpPara; Start, Finish: Integer): Integer;
var
  I: Integer;
  Control: THwpControl;
begin
  Result := 0;
  I := Start;
  while I < Finish do
  begin
    if Para.Text[I + 1] < ' ' then
    begin
      Control := Para.ControlAt(I);
      if (Control is THwpObject) and THwpObject(Control).IsLetter then
        Result := Max(Result, L.OuterHeight(THwpObject(Control)));
    end;
    Inc(I, Para.UnitsAt(I));
  end;
end;

{ Whether anything in the paragraph pushes its text away }
function HasFloats(Para: THwpPara): Boolean;
var
  I: Integer;
begin
  Result := False;
  for I := 0 to High(Para.Controls) do
    if (Para.Controls[I] is THwpObject) and not THwpObject(Para.Controls[I]).IsLetter and
      (THwpObject(Para.Controls[I]).Wrap in [hwSquare, hwTopBottom]) then
      Exit(True);
end;

function HasPageObject(Para: THwpPara): Boolean;
var
  I: Integer;
begin
  Result := False;
  for I := 0 to High(Para.Controls) do
    if (Para.Controls[I] is THwpObject) and not THwpObject(Para.Controls[I]).IsLetter and
      (THwpObject(Para.Controls[I]).VertRel < 2) then
      Exit(True);
end;

procedure THwpFlow.FlowPara(Para: THwpPara);
var
  Look: THwpParaLook;
  Info: THwpParaInfo;
  X, Room, I, J, Y, Finish, Start, Indent, ParaTop, Before, Ends, Font: Integer;
  Line: THwpLine;
  Lines: THwpLines;
  Spans: THwpSpans;
  Stored, Own, IsCached: Boolean;
  OldY: Integer;
  Object_: THwpObject;
  Need: Integer;
begin
  Look := L.Document.ParaLook(Para.Look);
  if Para.Breaks and 2 <> 0 then
    ColumnsChange(Para);
  if (Para.Breaks and 4 <> 0) or (Look.Attr1 and $80000 <> 0) then
  begin
    if not IsFresh then
    begin
      NextPage;
      LastY := -Endless;
    end;
  end
  else if (Para.Breaks and 8 <> 0) and not IsFresh then
  begin
    NextColumn;
    LastY := -Endless;
  end;
  Info := THwpParaInfo(L.InfoOf(Para));
  X := Look.Left div 2;
  Room := Max(Width - X - Look.Right div 2, 400);
  Stored := TakesLines and not Para.LinesStale and (Length(Para.Lines) > 0);
  Before := Look.Before div 2;
  if Para.Touched or not Stored then
  begin
    { From here on the places of the file are those of another text. }
    if Trusted and Stored and IsFresh then
      Cursor := Max(Cursor, Para.Lines[0].Y + Shift - Before);
    Trusted := False;
  end;
  if Stored and Overflows(L, Para, Info, Page) then
  begin
    Stored := False;
    Trusted := False;
  end;
  Own := Trusted;
  if Own and (Shift = 0) and (LastY = -Endless) and (Cursor > 0) and
    (Para.Lines[0].Y < Cursor - 100) and (Para.Breaks and 2 <> 0) then
    { Columns that begin below other ones count from there. }
    Shift := Cursor
  else if Own and IsStart and (Para.Lines[0].Y > Before) and not HasFloats(Para) then
    { A part of a longer text may keep the places it had there. }
    Shift := Before - Para.Lines[0].Y;
  IsStart := False;
  ParaTop := Cursor;
  if not IsFresh then
    Inc(ParaTop, Before)
  else if Own then
    ParaTop := Max(Cursor, Min(Para.Lines[0].Y + Shift, Cursor + Before))
  else if Cursor = 0 then
    Inc(ParaTop, Before);
  OldY := LastY;
  { Objects beside the text. Those in a text that begins in the next column go there. }
  if Length(Para.Controls) > 0 then
  begin
    J := 0;
    for I := 0 to High(Para.Controls) do
      if (Para.Controls[I] is THwpObject) and not THwpObject(Para.Controls[I]).IsLetter then
      begin
        Object_ := THwpObject(Para.Controls[I]);
        if (J = 0) and CanMove then
        begin
          if Own and not HasMoved and (Para.Lines[0].Y + Shift < LastY) and
            ((Object_.VertRel <> 2) or (Object_.Wrap <> hwTopBottom)) then
          begin
            NextColumn;
            LastY := -Endless;
            ParaTop := Cursor;
          end;
          J := 1;
        end;
        PlaceObject(Object_, ParaTop);
        if HasMoved then
          ParaTop := Max(ParaTop, 0);
      end;
  end;
  if HasMoved then
  begin
    { The lines behind count from the new column, but those of this paragraph may still have their
      old places. }
    if Own then
      Owed := OldY;
    LastY := -Endless;
    ParaTop := Cursor;
  end;
  Ends := 0;
  if Own then
  begin
    for I := 0 to High(Para.Lines) do
    begin
      Line := Para.Lines[I];
      if (Line.Start < 0) or (Line.Start > Length(Para.Text)) then Continue;
      if I < High(Para.Lines) then
        Finish := EnsureRange(Para.Lines[I + 1].Start, Line.Start, Length(Para.Text))
      else
        Finish := Length(Para.Text);
      Y := Line.Y + Shift;
      if Owed > -Endless then
        if Y < Owed then
        begin
          Owed := -Endless;
          LastY := -Endless;
          HasMoved := True;
        end
        else
        begin
          Owed := Max(Owed, Y);
          Y := Cursor;
        end;
      if CanMove and (Y < LastY) and (Shift = 0) and not HasMoved and (Line.Y = 0) and (I = 0) and
        (Ends + Cursor + Line.Height < Height * 7 div 10) and HasPageObject(Para) then
      begin
        { Beside something that belongs to the page some lines have no place of their own. }
        Shift := ParaTop - Line.Y;
        Y := ParaTop;
      end
      else if CanMove and (Y + Line.Height > Height + 600 + Ord(Para.Text = '') * Height div 5) and (Y >= LastY) and not IsFresh and
        (Line.Height <= Height) then
      begin
        { A file that was never put on pages }
        EndGround(True);
        NextColumn;
        Y := Cursor;
        Shift := Y - Line.Y;
      end
      else if CanMove and (Y < LastY) then
      begin
        EndGround(True);
        NextColumn;
        Y := Line.Y + Shift;
      end
      else if not CanMove and (Y < LastY) then
      begin
        { A cell that was cut by a page counts anew behind it. }
        if I = 0 then
          Y := ParaTop
        else
          Y := Ends;
        Shift := Y - Line.Y;
      end
      else if HasMoved and (Y < Cursor) and (I = 0) then
        { The table ended lower than it did. }
        for J := 0 to High(Holes) do
          if Holes[J].IsWide and (Y < Holes[J].Y + Holes[J].Height) and
            (Y + Line.Height > Holes[J].Y) then
            Y := Holes[J].Y + Holes[J].Height;
      HasMoved := False;
      LastY := Y;
      if Length(Para.Controls) > 0 then
      begin
        { What stands in the line may need more room than it did. }
        Need := NeedOfObjects(L, Para, Line.Start, Finish);
        if Need > Line.Height + Line.Height div 2 + 300 then
        begin
          case Look.Attr1 shr 20 and 3 of
            0: Line.Baseline := Line.Baseline + Need - Line.Height;
            2: Line.Baseline := Need div 2;
          end;
          Line.Height := Need;
          Trusted := False;
        end;
      end;
      if CanMove and (Line.Height > Height) and PlaceTallTable(Para, Line.Start, Finish, Y) then
      begin
        Trusted := False;
        LastY := -Endless;
        Ends := Cursor;
        Continue;
      end;
      GrowGround(Para, Look, Y, Line.Height);
      AddLine(Para, Line, Finish, Y);
      Ends := Y + Line.Height + Line.Spacing;
    end;
    Cursor := Ends + Look.After div 2;
    Exit;
  end;
  HasMoved := False;
  { Lines that were broken for this width, by the file or before }
  Lines := nil;
  if Stored then
  begin
    Lines := Para.Lines;
    for I := 0 to High(Lines) do
      if (Abs(Lines[I].Width - Room) > 100) or (Lines[I].Start > Length(Para.Text)) then
      begin
        Lines := nil;
        Break;
      end;
  end;
  if (Lines = nil) and (Info.Broken <> nil) and (Info.BrokenWidth = Room) then
    Lines := Info.Broken;
  IsCached := Lines <> nil;
  Start := 0;
  Y := ParaTop;
  I := 0;
  repeat
    FillChar(Line, SizeOf(Line), 0);
    Line.Start := Start;
    Font := 0;
    if IsCached then
      Line := Lines[I]
    else
      Font := L.Document.Look(Para.LookAt(Start)).Height;
    if Holes <> nil then
    begin
      SpansAt(Y, Max(Line.Height, Font), X, Room, Spans);
      if IsCached and ((Length(Spans) <> 1) or (Spans[0].Width <> Room)) then
      begin
        { Something stands beside it. }
        IsCached := False;
        Lines := nil;
        FillChar(Line, SizeOf(Line), 0);
        Line.Start := Start;
      end;
    end
    else
    begin
      SetLength(Spans, 1);
      Spans[0].X := X;
      Spans[0].Width := Room;
    end;
    for J := 0 to High(Spans) do
    begin
      if J > 0 then
      begin
        if Start >= Length(Para.Text) then Break;
        FillChar(Line, SizeOf(Line), 0);
        Line.Start := Start;
      end;
      Line.X := Spans[J].X;
      Line.Width := Spans[J].Width;
      if IsCached then
      begin
        if I < High(Lines) then
          Finish := Lines[I + 1].Start
        else
          Finish := Length(Para.Text);
      end
      else
      begin
        IndentOf(L, Para, Look, Start = 0, Indent);
        Finish := BreakLine(L, Para, Info, Look, Start, Line.Width - Indent, Line.X + Indent, Page);
        SizeLine(L, Para, Look, Finish, Line);
      end;
      if CanMove and (Line.Height > Height) and PlaceTallTable(Para, Line.Start, Finish, Y) then
      begin
        IsCached := False;
        Lines := nil;
        Ends := Cursor;
        Start := Finish;
        Break;
      end;
      if J = 0 then
      begin
        Need := NeedOf(Para, Line.Start, Finish);
        if CanMove and not IsFresh and (Y + Line.Height + Need > Height) then
        begin
          EndGround(True);
          NextColumn;
          Y := Cursor;
          { The objects of the new column may be in the way. }
          if Holes <> nil then
          begin
            IsCached := False;
            Lines := nil;
            Finish := Start;
            Break;
          end;
        end;
      end;
      GrowGround(Para, Look, Y, Line.Height);
      AddLine(Para, Line, Finish, Y);
      if (Holes = nil) and not IsCached then
      begin
        Line.Y := Y;
        SetLength(Lines, Length(Lines) + 1);
        Lines[High(Lines)] := Line;
      end;
      Ends := Max(Ends, Y + Line.Height + Line.Spacing);
      Start := Finish;
      Inc(I);
      if (Start > 0) and (Para.Text[Start] = #10) then Break;
    end;
    if Finish > Line.Start then
      Y := Ends
    else if Length(Para.Text) = 0 then
      Y := Ends;
    Ends := 0;
  until (Start >= Length(Para.Text)) and
    not ((Start > 0) and (Finish > Line.Start) and (Para.Text[Start] = #10));
  if not IsCached and (Holes = nil) then
  begin
    Info.Broken := Lines;
    Info.BrokenWidth := Room;
  end;
  Cursor := Y + Look.After div 2;
end;

{ THwpPageFlow }

constructor THwpPageFlow.Create(ALayout: THwpLayout);
begin
  inherited Create(ALayout, nil);
  Number := Max(1, L.Document.Starts[0]) - 1;
end;

destructor THwpPageFlow.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Notes) do
    Notes[I].Free;
  for I := 0 to High(Waiting) do
    Waiting[I].Free;
  inherited Destroy;
end;

function THwpPageFlow.CanMove: Boolean;
begin
  Result := True;
end;

procedure THwpPageFlow.Area(Rel: Integer; Upright: Boolean; out Start, Size: Integer);
begin
  if Upright then
    case Rel of
      0:
        begin
          Start := 0;
          Size := Sheet.Height;
        end;
    else
      Start := Sheet.BodyY;
      Size := Sheet.BodyHeight;
    end
  else
    case Rel of
      0:
        begin
          Start := 0;
          Size := Sheet.Width;
        end;
      1:
        begin
          Start := Sheet.BodyX;
          Size := Sheet.BodyWidth;
        end;
    else
      Start := Left;
      Size := Width;
    end;
end;

procedure THwpPageFlow.AddRule(X, Y, AWidth, AHeight, Kind, LineWidth: Integer; Color: THwpColor);
var
  Rule: THwpRuleBox;
begin
  Rule := THwpRuleBox.Create;
  Rule.X := X;
  Rule.Y := Y;
  Rule.Width := AWidth;
  Rule.Height := AHeight;
  Rule.Kind := Kind;
  Rule.LineWidth := LineWidth;
  Rule.Color := Color;
  Sheet.Add(Rule);
end;

procedure THwpPageFlow.StartPage;
var
  Inside, Outside: Integer;
begin
  Inc(Number);
  Sheet := THwpPage.Create;
  Sheet.Section := Section;
  Sheet.Number := Number;
  Sheet.Width := Paper.PaperWidth;
  Sheet.Height := Paper.PaperHeight;
  Inside := Paper.Left + Paper.Gutter;
  Outside := Paper.Right;
  { Bound on the left, or on the inner side of both pages }
  if (Paper.Attr shr 1 and 3 = 1) and not Odd(Number) then
  begin
    Inside := Paper.Right;
    Outside := Paper.Left + Paper.Gutter;
  end;
  Sheet.BodyX := Inside;
  Sheet.BodyWidth := Max(1000, Sheet.Width - Inside - Outside);
  Sheet.HeaderY := Paper.Top;
  Sheet.HeaderHeight := Paper.Header;
  Sheet.BodyY := Paper.Top + Paper.Header;
  Sheet.BodyHeight := Max(1000, Sheet.Height - Paper.Top - Paper.Header - Paper.Bottom - Paper.Footer);
  Sheet.FooterY := Sheet.BodyY + Sheet.BodyHeight;
  Sheet.FooterHeight := Paper.Footer;
  L.AddPage(Sheet);
  Frame := Sheet;
  Page := Number;
  Hidden := 0;
  ZoneTop := 0;
  ZoneEnd := 0;
  SetColumns(ColumnDef);
  EnterColumn(0);
end;

procedure THwpPageFlow.SetColumns(AControl: THwpColumnDef);
var
  I, N, Gap, Pen: Integer;
  Swap: THwpColumn;
begin
  ColumnDef := AControl;
  N := 1;
  if AControl <> nil then
    N := EnsureRange(AControl.Count, 1, 32);
  SetLength(Columns, N);
  if N = 1 then
  begin
    Columns[0].X := 0;
    Columns[0].Width := Sheet.BodyWidth;
    Exit;
  end;
  if AControl.SameWidth or (Length(AControl.Widths) < N) then
  begin
    Gap := Min(AControl.Gap, Sheet.BodyWidth div N);
    for I := 0 to N - 1 do
    begin
      Columns[I].Width := (Sheet.BodyWidth - Gap * (N - 1)) div N;
      Columns[I].X := I * (Columns[I].Width + Gap);
    end;
  end
  else
  begin
    Pen := 0;
    for I := 0 to N - 1 do
    begin
      Columns[I].X := Pen;
      Columns[I].Width := Max(400, Int64(AControl.Widths[I]) * Sheet.BodyWidth div 32768);
      Inc(Pen, Columns[I].Width);
      if I <= High(AControl.Gaps) then
        Inc(Pen, Int64(AControl.Gaps[I]) * Sheet.BodyWidth div 32768);
    end;
  end;
  if (AControl.Direction = 1) or (AControl.Direction = 2) and not Odd(Number) then
    for I := 0 to N div 2 - 1 do
    begin
      Swap := Columns[I];
      Columns[I] := Columns[N - 1 - I];
      Columns[N - 1 - I] := Swap;
    end;
end;

procedure THwpPageFlow.AddNote(Note: THwpFrame; Used: Integer);
var
  Gap, Cut, I, N: Integer;
  Rest: THwpFrame;
begin
  Gap := 0;
  if Def <> nil then
    if NotesHeight = 0 then
      Gap := Def.Footnotes.LineAbove + Def.Footnotes.LineBelow
    else
      Gap := Def.Footnotes.Between;
  Rest := nil;
  if (Used >= 0) and (Used + NotesHeight + Gap + Note.Height > Sheet.BodyHeight) then
  begin
    Cut := 0;
    { The notes stay in their order. }
    if Waiting = nil then
      Cut := Note.BreakAbove(0, Sheet.BodyHeight - Used - NotesHeight - Gap);
    if Cut <= 0 then
    begin
      { A column always takes something, or this would never end. }
      if (NotesHeight > 0) or (Waiting <> nil) or not IsFresh then
      begin
        SetLength(Waiting, Length(Waiting) + 1);
        Waiting[High(Waiting)] := Note;
        Exit;
      end;
    end
    else if Cut < Note.Height then
    begin
      Rest := THwpFrame.Create;
      Rest.List := Note.List;
      Rest.Width := Note.Width;
      Rest.Version := Note.Version;
      Rest.Height := Note.Height - Cut;
      N := 0;
      Note.Height := 0;
      for I := 0 to Note.Count - 1 do
        if Note[I].Y >= Cut then
        begin
          Dec(Note[I].Y, Cut);
          Rest.Add(Note[I]);
        end
        else
        begin
          Note.FItems[N] := Note[I];
          Note.Height := Max(Note.Height, Note[N].Y + Note[N].Height);
          Inc(N);
        end;
      Note.FCount := N;
    end;
  end;
  Inc(NotesHeight, Gap + Note.Height);
  Height := Sheet.BodyHeight - NotesHeight;
  SetLength(Notes, Length(Notes) + 1);
  Notes[High(Notes)] := Note;
  if Rest <> nil then
  begin
    SetLength(Waiting, Length(Waiting) + 1);
    Waiting[High(Waiting)] := Rest;
  end;
end;

procedure THwpPageFlow.EnterColumn(Index: Integer);
var
  Note: THwpFrame;
  Before: array of THwpFrame;
begin
  Column := Index;
  Left := Sheet.BodyX + Columns[Index].X;
  Width := Columns[Index].Width;
  Top := Sheet.BodyY;
  Height := Sheet.BodyHeight;
  Cursor := ZoneTop;
  IsFresh := True;
  LastY := -Endless;
  Holes := nil;
  Before := Waiting;
  Waiting := nil;
  for Note in Before do
    { Two lines of the text have to go above them. }
    AddNote(Note, 3000);
end;

{ Puts the notes below the column }
procedure THwpPageFlow.FinishColumn;
var
  I, J, Y, Length_: Integer;
begin
  EndGround(True);
  ZoneEnd := Max(ZoneEnd, Cursor);
  if Length(Notes) = 0 then Exit;
  Y := Sheet.BodyY + Sheet.BodyHeight - NotesHeight;
  if Def <> nil then
  begin
    Inc(Y, Def.Footnotes.LineAbove);
    if Def.Footnotes.LineKind > 0 then
    begin
      Length_ := Def.Footnotes.LineLength;
      { -1 five centimeters, -2 two, -3 a third, -4 the whole width }
      case Length_ of
        -1: Length_ := 14173;
        -2: Length_ := 5669;
        -3: Length_ := Width div 3;
      else
        if (Length_ <= 0) or (Length_ > Width) then
          Length_ := Width;
      end;
      AddRule(Left, Y, Length_, 0, Def.Footnotes.LineKind, Def.Footnotes.LineWidth,
        Def.Footnotes.LineColor);
    end;
    Inc(Y, Def.Footnotes.LineBelow);
  end;
  for I := 0 to High(Notes) do
  begin
    for J := 0 to Notes[I].Count - 1 do
    begin
      Inc(Notes[I][J].X, Left);
      if Notes[I][J] is THwpLineBox then
        THwpLineBox(Notes[I][J]).ColumnX := Left;
      Inc(Notes[I][J].Y, Y);
      Sheet.Add(Notes[I][J]);
    end;
    Inc(Y, Notes[I].Height);
    if Def <> nil then
      Inc(Y, Def.Footnotes.Between);
    Notes[I].FCount := 0;
    Notes[I].Free;
  end;
  Notes := nil;
  NotesHeight := 0;
end;

procedure THwpPageFlow.PlaceArea(List: THwpList; ListAttr: LongWord; Y, AHeight: Integer);
var
  Area: THwpFrame;
  I, Room, Start, Size: Integer;
begin
  Start := Y;
  { Each page has its own, for the number in it may differ. }
  L.FKeepsFrames := False;
  Area := L.MakeFrame(List, Sheet.BodyWidth, Number);
  L.FKeepsFrames := True;
  Room := AHeight - Area.Height;
  if Room > 0 then
    case ListAttr shr 5 and 3 of
      1: Inc(Y, Room div 2);
      2: Inc(Y, Room);
    end;
  for I := 0 to Area.Count - 1 do
  begin
    Inc(Area[I].X, Sheet.BodyX);
    Inc(Area[I].Y, Y);
    if Area[I] is THwpLineBox then
      THwpLineBox(Area[I]).ColumnX := Sheet.BodyX;
    if Area[I] is THwpObjectBox then
    begin
      { Objects of a master page may count from the paper. Those of headers and footers count from
        the area of these even when they say so. }
      with THwpObjectBox(Area[I]) do
      begin
        if Control.VertRel < 2 then
        begin
          Self.Area(Control.VertRel, True, Room, Size);
          if AHeight > 0 then
          begin
            Room := Start;
            Size := AHeight;
          end;
          case Control.VertAlign of
            1: Area[I].Y := Room + (Size - Area[I].Height) div 2 + Control.OffsetY;
            2: Area[I].Y := Room + Size - Area[I].Height - Control.OffsetY;
          else
            Area[I].Y := Room + Control.OffsetY;
          end;
        end;
        if Control.HorzRel < 2 then
        begin
          Self.Area(Control.HorzRel, False, Room, Size);
          if AHeight > 0 then
          begin
            Room := Sheet.BodyX;
            Size := Sheet.BodyWidth;
          end;
          case Control.HorzAlign of
            1: Area[I].X := Room + (Size - Area[I].Width) div 2 + Control.OffsetX;
            2: Area[I].X := Room + Size - Area[I].Width - Control.OffsetX;
          else
            Area[I].X := Room + Control.OffsetX;
          end;
        end;
      end;
    end;
    Sheet.Add(Area[I]);
  end;
  Area.FCount := 0;
  Area.Free;
end;

procedure THwpPageFlow.FinishPage;
var
  I, J, Kind, First: Integer;
  Master: THwpMaster;
  Border: THwpPageBorder;
  Text: THwpText;
  Box: THwpNumberBox;
  Data: RawByteString;
begin
  FinishColumn;
  { Lines between columns }
  if (Length(Columns) > 1) and (ColumnDef <> nil) and (ColumnDef.LineKind > 0) then
    for I := 1 to High(Columns) do
      AddRule(Sheet.BodyX + (Columns[I - 1].X + Columns[I - 1].Width + Columns[I].X) div 2,
        Sheet.BodyY + ZoneTop, 0, Sheet.BodyHeight - ZoneTop, ColumnDef.LineKind,
        ColumnDef.LineWidth, ColumnDef.LineColor);
  { 1 on odd pages, 2 on even ones }
  Kind := 2 - Ord(not Odd(Number));
  if Hidden and 1 = 0 then
  begin
    Text := Headers[Kind];
    if Text = nil then Text := Headers[0];
    Sheet.Header := Text;
    if Text <> nil then
      PlaceArea(Text.List, DataWord(Text.ListData, 4), Sheet.HeaderY, Sheet.HeaderHeight);
  end;
  if Hidden and 2 = 0 then
  begin
    Text := Footers[Kind];
    if Text = nil then Text := Footers[0];
    Sheet.Footer := Text;
    if Text <> nil then
      PlaceArea(Text.List, DataWord(Text.ListData, 4), Sheet.FooterY, Sheet.FooterHeight);
  end;
  if Def <> nil then
  begin
    if Hidden and 4 = 0 then
    begin
      Master := nil;
      for I := 0 to High(Def.Masters) do
        if not Def.Masters[I].Extra and ((Def.Masters[I].Pages = Kind) or
          (Def.Masters[I].Pages = 0) and (Master = nil)) then
          Master := Def.Masters[I];
      if Master <> nil then
      begin
        First := Sheet.Count;
        PlaceArea(Master.List, 0, Sheet.BodyY, 0);
        for J := First to Sheet.Count - 1 do
        begin
          { It lies behind everything else. }
          Sheet[J].Order := Sheet[J].Order - Endless;
          Sheet[J].Layer := -2;
        end;
      end;
    end;
    { Those for even and odd pages are always written, and count only without one for all. }
    Border := Def.Borders[0];
    if L.FDocument.BorderFill(Border.BorderFill).Equals(NoHwpBorders) and
      (Def.Borders[Kind].BorderFill > 0) then
      Border := Def.Borders[Kind];
    Sheet.BorderFill := Border.BorderFill;
    Sheet.HidesBorder := (Hidden and 8 <> 0) or not IsFirstPage and (Def.Flags and $100 <> 0);
    Sheet.HidesFill := (Hidden and 16 <> 0) or not IsFirstPage and (Def.Flags and $200 <> 0);
    Sheet.FillsPaper := Border.Attr shr 3 and 3 = 0;
    if Border.Attr and 1 <> 0 then
    begin
      { Measured from the paper }
      Sheet.BorderX := Border.Offsets[0];
      Sheet.BorderY := Border.Offsets[2];
      Sheet.BorderWidth := Sheet.Width - Border.Offsets[0] - Border.Offsets[1];
      Sheet.BorderHeight := Sheet.Height - Border.Offsets[2] - Border.Offsets[3];
    end
    else
    begin
      Sheet.BorderX := Sheet.BodyX - Border.Offsets[0];
      Sheet.BorderWidth := Sheet.BodyWidth + Border.Offsets[0] + Border.Offsets[1];
      Sheet.BorderY := Sheet.BodyY - Border.Offsets[2];
      Sheet.BorderHeight := Sheet.BodyHeight + Border.Offsets[2] + Border.Offsets[3];
      { With the header and the footer }
      if Border.Attr and 2 <> 0 then
      begin
        Dec(Sheet.BorderY, Sheet.HeaderHeight);
        Inc(Sheet.BorderHeight, Sheet.HeaderHeight);
      end;
      if Border.Attr and 4 <> 0 then
        Inc(Sheet.BorderHeight, Sheet.FooterHeight);
    end;
  end;
  if (PageNumber <> nil) and (Hidden and 32 = 0) then
  begin
    Data := PageNumber.Data;
    Kind := DataWord(Data, 0);
    I := Kind shr 8 and 15;
    if I in [1..10] then
    begin
      Box := THwpNumberBox.Create;
      Box.Text := HwpNumberText(Number, Kind and $FF);
      if DataChar(Data, 10) <> '' then
        Box.Text := DataChar(Data, 10) + ' ' + Box.Text + ' ' + DataChar(Data, 10);
      Box.X := Sheet.BodyX;
      Box.Width := Sheet.BodyWidth;
      Box.Look := L.FDocument.StyleIndex('쪽 번호');
      if Box.Look >= 0 then
        Box.Look := L.FDocument.Styles[Box.Look].Look;
      Box.Height := 1000;
      if Box.Look >= 0 then
        Box.Height := L.FDocument.Look(Box.Look).Height;
      { At the outer edge of the area for headers or footers, or amid the margin without one }
      if I in [1..3, 7, 9] then
        if Sheet.HeaderHeight > 0 then
          Box.Y := Sheet.HeaderY
        else
          Box.Y := (Sheet.BodyY - Box.Height) div 2
      else if Sheet.FooterHeight > 0 then
        Box.Y := Sheet.FooterY + Sheet.FooterHeight - Box.Height
      else
        Box.Y := Sheet.FooterY + (Sheet.Height - Sheet.FooterY) div 2 - Box.Height;
      case I of
        1, 4: Box.Align := haLeft;
        2, 5: Box.Align := haCenter;
        3, 6: Box.Align := haRight;
        7, 8: if Odd(Number) then Box.Align := haRight else Box.Align := haLeft;
        9, 10: if Odd(Number) then Box.Align := haLeft else Box.Align := haRight;
      end;
      Sheet.Add(Box);
    end;
  end;
  Sheet.Sort;
end;

procedure THwpPageFlow.NextColumn;
begin
  if Column < High(Columns) then
  begin
    FinishColumn;
    EnterColumn(Column + 1);
  end
  else
    NextPage;
end;

procedure THwpPageFlow.NextPage;
begin
  FinishPage;
  IsFirstPage := False;
  Shift := 0;
  StartPage;
end;

procedure THwpPageFlow.ColumnsChange(Para: THwpPara);
var
  I: Integer;
  Next: THwpColumnDef;
begin
  Next := nil;
  for I := 0 to High(Para.Controls) do
    if Para.Controls[I] is THwpColumnDef then
      Next := THwpColumnDef(Para.Controls[I]);
  if Next = nil then Exit;
  if Sheet.Count = 0 then
  begin
    SetColumns(Next);
    EnterColumn(0);
    Exit;
  end;
  FinishColumn;
  ZoneTop := ZoneEnd;
  Shift := 0;
  if ZoneTop > Sheet.BodyHeight - 1500 then
  begin
    ColumnDef := Next;
    NextPage;
    Exit;
  end;
  SetColumns(Next);
  EnterColumn(0);
end;

procedure THwpPageFlow.Controls(Para: THwpPara; Start, Finish: Integer);
var
  I, Place: Integer;
  Control: THwpControl;
  Note: THwpFrame;
begin
  if Length(Para.Controls) = 0 then Exit;
  for I := 0 to High(Para.Controls) do
  begin
    Control := Para.Controls[I];
    if not ((Control is THwpText) or (Control.Id = idPageHide) or (Control.Id = idPageNumber) or
      (Control.Id = idNewNumber)) then Continue;
    Place := Para.PlaceOf(Control);
    if (Place < Start) or (Place >= Finish) then Continue;
    case Control.Id of
      idHeader:
        begin
          if THwpText(Control).Pages = 0 then
          begin
            Headers[1] := nil;
            Headers[2] := nil;
          end;
          Headers[THwpText(Control).Pages] := THwpText(Control);
        end;
      idFooter:
        begin
          if THwpText(Control).Pages = 0 then
          begin
            Footers[1] := nil;
            Footers[2] := nil;
          end;
          Footers[THwpText(Control).Pages] := THwpText(Control);
        end;
      idPageHide: Hidden := Hidden or LongWord(DataWord(Control.Data, 0));
      idPageNumber: PageNumber := Control;
      idNewNumber:
        if DataWord(Control.Data, 0) and 15 = 0 then
        begin
          Number := DataWord(Control.Data, 4);
          Sheet.Number := Number;
          Page := Number;
        end;
      idFootnote:
        begin
          Note := L.MakeFrame(THwpText(Control).List, Width, Page);
          { Lines from the file have the room that they need. }
          if Trusted then
            AddNote(Note, -1)
          else
            AddNote(Note, LineEnd);
        end;
    end;
  end;
end;

function THwpPageFlow.NeedOf(Para: THwpPara; Start, Finish: Integer): Integer;
var
  I, Place: Integer;
  Note: THwpFrame;
begin
  Result := 0;
  for I := 0 to High(Para.Controls) do
    if Para.Controls[I].Id = idFootnote then
    begin
      Place := Para.PlaceOf(Para.Controls[I]);
      if (Place < Start) or (Place >= Finish) then Continue;
      Note := L.MakeFrame(THwpText(Para.Controls[I]).List, Width, Page);
      if Def <> nil then
        if NotesHeight = 0 then
          Inc(Result, Def.Footnotes.LineAbove + Def.Footnotes.LineBelow)
        else
          Inc(Result, Def.Footnotes.Between);
      { One line of it is enough, and the rest can go to the next page. }
      if (Note.Count > 0) and (Note[0] is THwpLineBox) then
        Inc(Result, Min(Note.Height, Note[0].Height))
      else
        Inc(Result, Note.Height);
      Note.Free;
      Exit;
    end;
end;

procedure THwpPageFlow.PlaceEndnotes(Look: THwpNoteLook; const List: array of THwpText);
var
  I: Integer;
begin
  if Length(List) = 0 then Exit;
  Trusted := False;
  Shift := 0;
  Inc(Cursor, Look.LineAbove);
  if Cursor + 2000 > Height then
    NextColumn;
  if Look.LineKind > 0 then
  begin
    I := Look.LineLength;
    if (I <= 0) or (I > Width) then
      I := Width;
    AddRule(Left, Top + Cursor, I, 0, Look.LineKind, Look.LineWidth, Look.LineColor);
  end;
  Inc(Cursor, Look.LineBelow);
  for I := 0 to High(List) do
  begin
    Trusted := False;
    FlowList(List[I].List);
    Inc(Cursor, Look.Between);
  end;
end;

procedure THwpPageFlow.DoSection(Index: Integer);
var
  List: THwpList;
  I, J, K, First, Last: Integer;
  Ends: array of THwpText;
  Next: THwpColumnDef;
begin
  Section := Index;
  List := L.Document.Sections[Index].List;
  Def := L.Document.Sections[Index].Def;
  if Def <> nil then
  begin
    Paper := Def.Page;
    if Def.FirstPage > 0 then
      Number := Def.FirstPage - 1;
  end
  else if Index = 0 then
    Paper := DefaultHwpPage;
  if Paper.Width < 1000 then
    Paper := DefaultHwpPage;
  Next := nil;
  if List.Count > 0 then
    for I := 0 to High(List[0].Controls) do
      if List[0].Controls[I] is THwpColumnDef then
        Next := THwpColumnDef(List[0].Controls[I]);
  ColumnDef := Next;
  Trusted := L.FUsesLines;
  Shift := 0;
  LastY := -Endless;
  HasMoved := False;
  Owed := -Endless;
  IsStart := True;
  StartPage;
  { Some things are not on the first page. }
  if Def <> nil then
    Hidden := Def.Flags and $3F;
  IsFirstPage := True;
  FlowList(List);
  { The notes of a section, or at its end those of all sections }
  Ends := nil;
  if (Def <> nil) and (Def.Endnotes.Attr shr 8 and 3 = 1) then
  begin
    First := Index;
    Last := Index;
  end
  else if Index = High(L.Document.Sections) then
  begin
    First := 0;
    Last := Index;
  end
  else
  begin
    First := 0;
    Last := -1;
  end;
  for K := First to Last do
  begin
    if (K <> Index) and (L.Document.Sections[K].Def <> nil) and
      (L.Document.Sections[K].Def.Endnotes.Attr shr 8 and 3 = 1) then Continue;
    List := L.Document.Sections[K].List;
    for I := 0 to List.Count - 1 do
      for J := 0 to High(List[I].Controls) do
        if List[I].Controls[J].Id = idEndnote then
        begin
          SetLength(Ends, Length(Ends) + 1);
          Ends[High(Ends)] := THwpText(List[I].Controls[J]);
        end;
  end;
  if Def <> nil then
    PlaceEndnotes(Def.Endnotes, Ends)
  else
    PlaceEndnotes(HwpNoteLookDefault(True), Ends);
  while Waiting <> nil do
    NextColumn;
  FinishPage;
end;

end.
