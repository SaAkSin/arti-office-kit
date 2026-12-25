unit Office.Hwp.Edit;

{ Changes a HWP document: the selection, typing, looks, tables, pictures, notes, headers, searching,
  the clipboard, and taking changes back.

  Before a change, the paragraphs of the section that it is in are copied with everything inside of
  them, and the copies are what taking back puts in their place. A paragraph that nobody touched
  still knows the part of the file it came from, and so do the copies. }

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Math, Office.Hwp.Types, Office.Hwp.Document;

type
  THwpPlace = record
    Para: THwpPara;
    Index: Integer;
  end;

  { A place that outlives the paragraphs: the section, the paragraph, then the control, its text
    and the paragraph in there as often as it takes, and the place in the text }
  THwpPath = array of Integer;

  THwpEditKind = (heOther, heTyping, heDeleting);

  THwpLookKind = (hlBold, hlItalic, hlUnderline, hlStrike, hlVertical, hlFont, hlSize, hlColor,
    hlShade, hlSpacing, hlRatio, hlPlain);
  THwpLookChange = record
    Kind: THwpLookKind;
    Value: Int64;
    Text: string;
  end;

  THwpParaKind = (hpAlign, hpSpacing, hpLeft, hpRight, hpIndent, hpBefore, hpAfter, hpFill,
    hpLevel);
  THwpParaChange = record
    Kind: THwpParaKind;
    Value: Int64;
  end;

  THwpCellRange = record
    Table: THwpTable;
    Top, Left, Bottom, Right: Integer;
    function IsGiven: Boolean;
    function IsWide: Boolean;
    function Holds(Cell: THwpCell): Boolean;
  end;

  THwpSides = (hbAll, hbOutside, hbInside, hbTop, hbBottom, hbLeft, hbRight, hbNone);

  THwpHeading = record
    Para: THwpPara;
    Level: Integer;
    Text: string;
  end;
  THwpHeadings = array of THwpHeading;

  { Paragraphs that were copied, and what they look like in the document they are from }
  THwpClip = class
  public
    List: THwpList;
    Source: THwpDocument;
    { Only words were copied, and no end of a paragraph. }
    IsInline: Boolean;
    constructor Create;
    destructor Destroy; override;
  end;

  THwpEditor = class
  private type
    { Paragraphs of a section that others took the place of }
    TPart = record
      Section, First: Integer;
      Paras: THwpParas;
      { How many there are now }
      Count: Integer;
    end;
    TStep = record
      Parts: array of TPart;
      Anchor, Caret, NewAnchor, NewCaret: THwpPath;
      Number: Int64;
      Kind: THwpEditKind;
    end;
  private
    FDocument: THwpDocument;
    FAnchor, FCaret: THwpPlace;
    FObject: THwpObject;
    FUndo, FRedo: array of TStep;
    FStep: TStep;
    FDepth: Integer;
    FVersion, FNumber, FSaved, FNextNumber: Int64;
    FLastTyping: THwpPlace;
    { How many paragraphs the section had when its last part was copied }
    FTotal: Integer;
    { The look of the next letters when it is not that of the text, or -1 }
    FPending: Integer;
    FOnChange: TNotifyEvent;
    procedure FreeStep(var Step: TStep);
    procedure ClearRedo;
    procedure Swap(var Step: TStep; Backwards: Boolean);
    procedure Announce;
    procedure CountPart;
    procedure CoverRange(Section, First, Last: Integer);
    procedure CoverSection(Section: Integer);
    procedure MarkOuter(List: THwpList);
    procedure RemoveUnits(Para: THwpPara; First, Last: Integer);
    procedure DeleteRange(const First, Last: THwpPlace);
    procedure ClearCells(const Range: THwpCellRange);
    procedure ChangeLetters(Para: THwpPara; First, Last: Integer; const Change: THwpLookChange;
      Inside: Boolean);
    function LookWith(Index: Integer; const Change: THwpLookChange): Integer;
    function SelectedParas: THwpParas;
    function RawSelection(out First, Last: THwpPlace): Boolean;
    function LettersOf(Para: THwpPara): UnicodeString;
    procedure CopyControls(Para: THwpPara; From: THwpDocument);
    procedure AdoptPara(Para: THwpPara; From: THwpDocument);
    procedure InsertPara(After: THwpPara; Para: THwpPara);
    function NewCell(Table: THwpTable; Model: THwpCell): THwpCell;
    function StylePara(Style: Integer): THwpPara;
    procedure RemoveCell(Table: THwpTable; Index: Integer);
    procedure FinishTable(Table: THwpTable);
    procedure PutCaret(Para: THwpPara; Index: Integer);
    procedure SideOf(Table: THwpTable; Cell: THwpCell; Side: Integer; const Border: THwpBorder);
    function TopOf(Para: THwpPara; out Section: Integer): THwpPara;
    procedure ScaleDrawing(Drawing: THwpDrawing; X, Y: Double);
    function FirstControl(Section: Integer; Id: LongWord; Pages: Integer): THwpControl;
    function SectionHead(Section: Integer): Integer;
    function FieldEnd(Para: THwpPara; Index: Integer): Integer;
    function FieldStart(Para: THwpPara; Index: Integer): Integer;
  public
    { The document stays with the caller. }
    constructor Create(ADocument: THwpDocument);
    destructor Destroy; override;

    { Places }
    function PathOf(const Place: THwpPlace): THwpPath;
    function PlaceOf(const Path: THwpPath): THwpPlace;
    function SectionOf(Para: THwpPara): Integer;
    { Below 0 when A is before B. Both have to be in the same text. }
    function Compare(const A, B: THwpPlace): Integer;
    { Nothing of it can be seen between the letters. }
    function IsHidden(Para: THwpPara; Index: Integer): Boolean;
    { Behind the controls that every paragraph can begin with, such as the look of the section }
    function StartOf(Para: THwpPara): Integer;
    function NextPlace(const From: THwpPlace; Forward: Boolean): THwpPlace;
    function NextWord(const From: THwpPlace; Forward: Boolean): THwpPlace;
    { All paragraphs in the order they are read in, with those in tables and so on }
    function AllParas: THwpParas;
    { The width that the text has where a paragraph is }
    function RoomOf(Para: THwpPara): Integer;

    { The selection }
    procedure Select(const Anchor, Caret: THwpPlace);
    procedure SelectAll;
    procedure SelectWord(const At: THwpPlace);
    procedure SelectPara(const At: THwpPlace);
    procedure SelectObject(Control: THwpObject);
    function HasSelection: Boolean;
    { The two ends in the text that both are in. False when nothing or cells are selected }
    function Selection(out First, Last: THwpPlace): Boolean;
    function SelectedText: string;
    { More than one cell, or the one with the caret }
    function SelectedCells: THwpCellRange;
    function CellsSelected: Boolean;

    { Between Begin and End all belongs together. Cover tells what is going to be changed. }
    procedure BeginEdit(Kind: THwpEditKind = heOther);
    procedure EndEdit;
    procedure Cover(Para: THwpPara);
    procedure Undo;
    procedure Redo;
    function CanUndo: Boolean;
    function CanRedo: Boolean;
    function Modified: Boolean;
    procedure MarkSaved;

    { Text }
    { Line feeds begin new paragraphs, tabs are tabs, and #11 is a new line. }
    procedure InsertText(const Text: string);
    procedure SplitParagraph;
    { "line", "page" or "column" }
    procedure InsertBreak(const Kind: string);
    procedure DeleteSelection;
    procedure DeleteBack(ByWord: Boolean = False);
    procedure DeleteForward(ByWord: Boolean = False);

    { Looks }
    function CaretLook: THwpLook;
    function CaretParaLook: THwpParaLook;
    procedure FormatText(Kind: THwpLookKind; Value: Int64; const Text: string = '');
    procedure FormatParas(Kind: THwpParaKind; Value: Int64);
    procedure SetStyle(Index: Integer);
    procedure SetList(Kind: THwpHead; const Sign: string = '');
    procedure ChangeLevel(By: Integer);

    { Things in the text }
    procedure InsertControl(Control: THwpControl);
    { Smaller when the text around has no room for it. Highest is 0 for any height. }
    procedure InsertPicture(const Data: TBytes; const Extension: string; Width, Height: Integer;
      Highest: Integer = 0);
    procedure InsertShape(Kind: THwpDrawingKind; HasText: Boolean; Width, Height: Integer);
    procedure InsertEquation(const Script: string; Width, Height, Baseline: Integer);
    procedure ChangeEquation(Equation: THwpEquation; const Script: string; Width, Height,
      Baseline: Integer);
    procedure InsertNote(IsEndnote: Boolean);
    { A number that shows the page it is on }
    procedure InsertPageNumber;
    { On all pages of the section with the caret. 0 takes them away, 2 is above in the middle, 5
      below in the middle, and so on. }
    procedure SetPageNumbers(Where: Integer);
    function PageNumberPlace: Integer;
    procedure InsertLink(const Address, Text: string);
    procedure RemoveLink;
    { For what is selected, or in the place of the link with the caret }
    procedure SetLink(const Address: string);
    function LinkAt(const At: THwpPlace): string;
    { Goes to the header or the footer of a section, which is made when there is none }
    procedure OpenHeader(Section: Integer; IsHeader: Boolean; Existing: THwpText);
    procedure ResizeObject(Control: THwpObject; Width, Height: Integer);
    procedure MoveObject(Control: THwpObject; ByX, ByY: Integer);
    { 0 like a letter, 1 the text goes around it, 2 above and below it, 3 behind the text, 4 before
      it }
    procedure SetWrap(Control: THwpObject; Value: Integer);

    { Tables }
    procedure InsertTable(Rows, Cols: Integer);
    procedure InsertRow(Below: Boolean);
    procedure InsertColumn(Behind: Boolean);
    procedure DeleteRows;
    procedure DeleteColumns;
    procedure DeleteTable;
    procedure MergeCells;
    procedure SplitCells(Rows, Cols: Integer);
    procedure EvenColumns;
    procedure EvenRows;
    procedure MoveColumnEdge(Table: THwpTable; Col, By: Integer);
    procedure MoveRowEdge(Table: THwpTable; Row, By: Integer);
    procedure SetBorders(Sides: THwpSides; Kind, Width: Integer; Color: THwpColor);
    { NoHwpColor takes it away. }
    procedure SetCellColor(Color: THwpColor);
    procedure SetCellAlign(Value: Integer);
    procedure SetHeaderRow(Value: Boolean);
    { The next cell, or a new row behind the last one. False outside of tables }
    function GoToCell(Forward: Boolean): Boolean;

    { Sections }
    procedure SetPage(Section: Integer; const Page: THwpPageDef);
    procedure SetColumns(Section, Count, Gap: Integer);
    function ColumnCount(Section: Integer): Integer;

    { Search }
    function FindText(const Text: string; const From: THwpPlace; MatchCase, Backwards: Boolean;
      out First, Last: THwpPlace): Boolean;
    function ReplaceAll(const Text, Replacement: string; MatchCase: Boolean): Integer;
    function Headings: THwpHeadings;

    { The clipboard }
    function CopySelection: THwpClip;
    procedure Paste(Clip: THwpClip);

    property Document: THwpDocument read FDocument;
    property Anchor: THwpPlace read FAnchor;
    property Caret: THwpPlace read FCaret;
    { A picture, a table and so on that is selected itself }
    property SelectedObject: THwpObject read FObject;
    { Another number after every change of the text }
    property Version: Int64 read FVersion;
    property OnChange: TNotifyEvent read FOnChange write FOnChange;
  end;

function HwpPlace(Para: THwpPara; Index: Integer): THwpPlace;
function SamePlace(const A, B: THwpPlace): Boolean;

{ Parts of a document. They belong to the caller until they are put into a text. }
function NewHwpPara(Style, ParaLook, Look: Integer): THwpPara;
{ With the looks of the style, or of the first one when there is none with this number }
function NewHwpStylePara(Document: THwpDocument; Style: Integer): THwpPara;
{ It stands in the text like a letter. }
function NewHwpPicture(Document: THwpDocument; const Data: TBytes; const Extension: string;
  Width, Height: Integer): THwpShape;
{ 0 for the page, 1 for a footnote, 2 for an endnote and 6 for the number of pages. Behind is a
  sign after it, or #0. }
function NewHwpNumber(Kind: Integer; Behind: WideChar): THwpControl;
{ With a paragraph that has the number and a space }
function NewHwpNote(Document: THwpDocument; IsEndnote: Boolean): THwpText;
{ Without a paragraph. Pages is 0 for all pages, 1 for even ones and 2 for odd ones. }
function NewHwpHeader(Document: THwpDocument; Section: Integer; IsHeader: Boolean;
  Pages: Integer): THwpText;
function NewHwpLink(Document: THwpDocument; const Address: string): THwpField;
{ The end of a field, as Hangul or as HWPX says it }
function HwpFieldEnd(Field: THwpField; IsXml: Boolean): UnicodeString;

implementation

uses
  StrUtils, Office.Hwp.Records;

const
  MaxSteps = 200;
  { The margins of a new cell on both sides, and above and below }
  CellSide = 510;
  CellTop = 141;

function HwpPlace(Para: THwpPara; Index: Integer): THwpPlace;
begin
  Result.Para := Para;
  Result.Index := Index;
end;

function SamePlace(const A, B: THwpPlace): Boolean;
begin
  Result := (A.Para = B.Para) and (A.Index = B.Index);
end;

function THwpCellRange.IsGiven: Boolean;
begin
  Result := Table <> nil;
end;

function THwpCellRange.IsWide: Boolean;
var
  Cell: THwpCell;
begin
  Result := False;
  if Table = nil then Exit;
  Cell := Table.CellAt(Top, Left);
  Result := (Cell <> nil) and ((Cell.Row + Cell.RowSpan - 1 < Bottom) or
    (Cell.Col + Cell.ColSpan - 1 < Right));
end;

function THwpCellRange.Holds(Cell: THwpCell): Boolean;
begin
  Result := (Cell.Row >= Top) and (Cell.Row <= Bottom) and (Cell.Col >= Left) and
    (Cell.Col <= Right);
end;

constructor THwpClip.Create;
begin
  inherited Create;
  List := THwpList.Create;
end;

destructor THwpClip.Destroy;
begin
  List.Free;
  Source.Free;
  inherited Destroy;
end;

function NewHwpPara(Style, ParaLook, Look: Integer): THwpPara;
begin
  Result := THwpPara.Create;
  Result.Style := Style;
  Result.Look := ParaLook;
  SetLength(Result.Runs, 1);
  Result.Runs[0].Start := 0;
  Result.Runs[0].Look := Look;
  Result.LinesStale := True;
  Result.Touched := True;
end;

function NewHwpStylePara(Document: THwpDocument; Style: Integer): THwpPara;
begin
  if (Style < 0) or (Style > High(Document.Styles)) then
    Style := 0;
  if Document.Styles = nil then
    Result := NewHwpPara(0, 0, 0)
  else
    Result := NewHwpPara(Style, Document.Styles[Style].ParaLook, Document.Styles[Style].Look);
end;

function NewHwpPicture(Document: THwpDocument; const Data: TBytes; const Extension: string;
  Width, Height: Integer): THwpShape;
var
  Drawing: THwpDrawing;
begin
  Result := THwpShape.Create(idShape);
  Result.Attr := $042A2211;
  Result.InstanceId := Document.NextInstance;
  Drawing := THwpDrawing.Create(hdPicture);
  Result.Drawing := Drawing;
  Drawing.Changed := True;
  Drawing.OwnWidth := Max(75, Width);
  Drawing.OwnHeight := Max(75, Height);
  Drawing.Width := Drawing.OwnWidth;
  Drawing.Height := Drawing.OwnHeight;
  Drawing.CropRight := Drawing.OwnWidth;
  Drawing.CropBottom := Drawing.OwnHeight;
  Drawing.PictureWidth := Drawing.OwnWidth;
  Drawing.PictureHeight := Drawing.OwnHeight;
  SetLength(Drawing.Points, 4);
  Drawing.Points[1].X := Drawing.OwnWidth;
  Drawing.Points[2].X := Drawing.OwnWidth;
  Drawing.Points[2].Y := Drawing.OwnHeight;
  Drawing.Points[3].Y := Drawing.OwnHeight;
  Drawing.Picture := Document.AddPicture(Data, Extension);
  Result.Width := Drawing.Width;
  Result.Height := Drawing.Height;
  Drawing.CenterX := Drawing.Width div 2;
  Drawing.CenterY := Drawing.Height div 2;
end;

function NewHwpNumber(Kind: Integer; Behind: WideChar): THwpControl;
var
  Data: THwpBytes;
begin
  Result := NewHwpControl(idAutoNumber);
  Data.Clear;
  Data.U32(Kind);
  Data.U16(1);
  Data.U16(0);
  Data.U16(0);
  Data.U16(Ord(Behind));
  Result.Data := Data.Text;
  Result.Touched := True;
end;

function NewHwpNote(Document: THwpDocument; IsEndnote: Boolean): THwpText;
var
  Number: THwpControl;
  Data: THwpBytes;
  Para: THwpPara;
begin
  if IsEndnote then
    Result := THwpText.Create(idEndnote)
  else
    Result := THwpText.Create(idFootnote);
  Data.Clear;
  Data.U32(1);
  Data.U16(0);
  Data.U16(Ord(')'));
  Data.U32(0);
  Data.U32(Document.NextInstance and $3FFFFFFF);
  Result.Data := Data.Text;
  Data.Clear;
  Data.U16(1);
  Data.U32(0);
  Data.U16(0);
  Data.U32(0);
  Data.U32(0);
  Result.ListData := Data.Text;
  Para := NewHwpStylePara(Document, Document.StyleIndex(IfThen(IsEndnote, '미주', '각주')));
  Result.List.Add(Para);
  Number := NewHwpNumber(1 + Ord(IsEndnote), ')');
  Para.InsertControl(0, Number, Para.Runs[0].Look);
  Para.Insert(8, ' ', Para.Runs[0].Look);
end;

function NewHwpHeader(Document: THwpDocument; Section: Integer; IsHeader: Boolean;
  Pages: Integer): THwpText;
var
  Id: LongWord;
  Data: THwpBytes;
  Def: THwpSectionDef;
begin
  Id := idFooter;
  if IsHeader then
    Id := idHeader;
  Result := THwpText.Create(Id);
  Data.Clear;
  Data.U32(Pages);
  Data.U32(1);
  Result.Data := Data.Text;
  Data.Clear;
  Data.U16(1);
  Data.U32(LongWord(Ord(not IsHeader)) * 2 shl 21);
  Data.U16(0);
  Def := Document.Sections[Section].Def;
  if Def <> nil then
  begin
    Data.U32(Def.Page.PaperWidth - Def.Page.Left - Def.Page.Right);
    if IsHeader then
      Data.U32(Def.Page.Header)
    else
      Data.U32(Def.Page.Footer);
  end;
  Result.ListData := Data.Text + StringOfChar(#0, 18);
  Result.Touched := True;
end;

{ The address as the command of a link has it }
function LinkCommand(const Address: string): string;
begin
  Result := StringReplace(Address, '\', '\\', [rfReplaceAll]);
  Result := StringReplace(Result, ':', '\:', [rfReplaceAll]);
  Result := StringReplace(Result, ';', '\;', [rfReplaceAll]) + ';1;0;0;';
end;

function NewHwpLink(Document: THwpDocument; const Address: string): THwpField;
var
  Data: THwpBytes;
begin
  Result := THwpField.Create(idFieldLink);
  Result.Command := LinkCommand(Address);
  Result.FieldId := Document.NextInstance;
  Data.Clear;
  Data.U32(0);
  Data.U8(0);
  Data.Words(Result.Command);
  Data.U32(Result.FieldId);
  Data.U32(0);
  Result.Data := Data.Text;
  Result.Touched := True;
end;

function HwpFieldEnd(Field: THwpField; IsXml: Boolean): UnicodeString;
begin
  Result := ControlUnits(4, Field.Id);
  if IsXml then
  begin
    Result[4] := WideChar(Field.FieldId and $FFFF);
    Result[5] := WideChar(Field.FieldId shr 16);
  end
  else
  begin
    Result[3] := WideChar(Ord(Result[3]) and $FF or $900);
    Result[4] := #1;
  end;
end;

{ THwpEditor }

constructor THwpEditor.Create(ADocument: THwpDocument);
var
  Para: THwpPara;
begin
  inherited Create;
  FDocument := ADocument;
  FPending := -1;
  Para := FDocument.Sections[0].List[0];
  FCaret := HwpPlace(Para, StartOf(Para));
  FAnchor := FCaret;
end;

destructor THwpEditor.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(FUndo) do
    FreeStep(FUndo[I]);
  ClearRedo;
  FreeStep(FStep);
  inherited Destroy;
end;

procedure THwpEditor.FreeStep(var Step: TStep);
var
  I, J: Integer;
begin
  for I := 0 to High(Step.Parts) do
    for J := 0 to High(Step.Parts[I].Paras) do
      Step.Parts[I].Paras[J].Free;
  Step := Default(TStep);
end;

procedure THwpEditor.ClearRedo;
var
  I: Integer;
begin
  for I := 0 to High(FRedo) do
    FreeStep(FRedo[I]);
  FRedo := nil;
end;

procedure THwpEditor.Announce;
begin
  if Assigned(FOnChange) then
    FOnChange(Self);
end;

{ Places }

function THwpEditor.TopOf(Para: THwpPara; out Section: Integer): THwpPara;
begin
  Result := Para;
  while (Result.List <> nil) and (Result.List.Owner <> nil) do
    Result := Result.List.Owner.Para;
  Section := High(FDocument.Sections);
  while (Section > 0) and (FDocument.Sections[Section].List <> Result.List) do
    Dec(Section);
end;

function THwpEditor.SectionOf(Para: THwpPara): Integer;
begin
  TopOf(Para, Result);
end;

function THwpEditor.PathOf(const Place: THwpPlace): THwpPath;
var
  Para: THwpPara;
  Control: THwpControl;
  I: Integer;
begin
  Result := [Place.Index];
  Para := Place.Para;
  if Para = nil then Exit(nil);
  while Para.List.Owner <> nil do
  begin
    Control := Para.List.Owner;
    I := Control.ListCount - 1;
    while (I > 0) and (Control.ListAt(I) <> Para.List) do
      Dec(I);
    Insert(Para.List.IndexOf(Para), Result, 0);
    Insert(I, Result, 0);
    I := High(Control.Para.Controls);
    while (I > 0) and (Control.Para.Controls[I] <> Control) do
      Dec(I);
    Insert(I, Result, 0);
    Para := Control.Para;
  end;
  Insert(Para.List.IndexOf(Para), Result, 0);
  Insert(SectionOf(Para), Result, 0);
end;

function THwpEditor.PlaceOf(const Path: THwpPath): THwpPlace;
var
  I: Integer;
  List: THwpList;
  Control: THwpControl;
begin
  Result.Index := 0;
  I := 0;
  if Path <> nil then
    I := EnsureRange(Path[0], 0, High(FDocument.Sections));
  List := FDocument.Sections[I].List;
  if Length(Path) < 3 then
    Exit(HwpPlace(List[0], StartOf(List[0])));
  Result.Para := List[EnsureRange(Path[1], 0, List.Count - 1)];
  I := 2;
  while I + 2 < High(Path) do
  begin
    if Path[I] > High(Result.Para.Controls) then Break;
    Control := Result.Para.Controls[Path[I]];
    if Path[I + 1] >= Control.ListCount then Break;
    List := Control.ListAt(Path[I + 1]);
    if List.Count = 0 then Break;
    Result.Para := List[EnsureRange(Path[I + 2], 0, List.Count - 1)];
    Inc(I, 3);
  end;
  Result.Index := EnsureRange(Path[High(Path)], StartOf(Result.Para), Length(Result.Para.Text));
end;

function THwpEditor.Compare(const A, B: THwpPlace): Integer;
begin
  if A.Para = B.Para then
    Result := A.Index - B.Index
  else
    Result := A.Para.List.IndexOf(A.Para) - B.Para.List.IndexOf(B.Para);
end;

function THwpEditor.IsHidden(Para: THwpPara; Index: Integer): Boolean;
var
  Control: THwpControl;
begin
  Result := False;
  if Index >= Length(Para.Text) then Exit;
  case Ord(Para.Text[Index + 1]) of
    4, 8: Result := True;
    0..3, 5..7, 11..23:
      begin
        Control := Para.ControlAt(Index);
        if Control = nil then
          Result := True
        else if Control is THwpObject then
          Result := not THwpObject(Control).IsLetter
        else
          Result := (Control.Id <> idAutoNumber) and (Control.Id <> idCompose) and
            (Control.Id <> idRuby) and (Control.Id <> idFootnote) and (Control.Id <> idEndnote);
      end;
  end;
end;

function THwpEditor.StartOf(Para: THwpPara): Integer;
var
  Control: THwpControl;
begin
  Result := 0;
  while Result < Length(Para.Text) do
  begin
    Control := Para.ControlAt(Result);
    if (Control = nil) or (Control is THwpObject) or (Control is THwpField) or
      not IsHidden(Para, Result) then Exit;
    Inc(Result, Para.UnitsAt(Result));
  end;
end;

function UnitsBefore(Para: THwpPara; Index: Integer): Integer;
var
  At: Integer;
begin
  { Only from the start it is known where wide units begin. }
  At := 0;
  Result := 0;
  while At < Index do
  begin
    Result := Para.UnitsAt(At);
    Inc(At, Result);
  end;
end;

function THwpEditor.NextPlace(const From: THwpPlace; Forward: Boolean): THwpPlace;
var
  At: Integer;
begin
  Result := From;
  if Forward then
  begin
    while (Result.Index < Length(Result.Para.Text)) and IsHidden(Result.Para, Result.Index) do
      Inc(Result.Index, Result.Para.UnitsAt(Result.Index));
    if Result.Index < Length(Result.Para.Text) then
      Inc(Result.Index, Result.Para.UnitsAt(Result.Index))
    else if Result.Index = From.Index then
    begin
      At := Result.Para.List.IndexOf(Result.Para);
      if At < Result.Para.List.Count - 1 then
      begin
        Result.Para := Result.Para.List[At + 1];
        Result.Index := StartOf(Result.Para);
      end
      else if Result.Para.List.Owner = nil then
      begin
        At := SectionOf(Result.Para);
        if At < High(FDocument.Sections) then
        begin
          Result.Para := FDocument.Sections[At + 1].List[0];
          Result.Index := StartOf(Result.Para);
        end;
      end;
    end;
    Exit;
  end;
  while (Result.Index > StartOf(Result.Para)) and
    IsHidden(Result.Para, Result.Index - UnitsBefore(Result.Para, Result.Index)) do
    Dec(Result.Index, UnitsBefore(Result.Para, Result.Index));
  if Result.Index > StartOf(Result.Para) then
    Dec(Result.Index, UnitsBefore(Result.Para, Result.Index))
  else if Result.Index = From.Index then
  begin
    At := Result.Para.List.IndexOf(Result.Para);
    if At > 0 then
      Result.Para := Result.Para.List[At - 1]
    else if Result.Para.List.Owner = nil then
    begin
      At := SectionOf(Result.Para);
      if At > 0 then
        with FDocument.Sections[At - 1] do
          Result.Para := List[List.Count - 1];
    end;
    if Result.Para <> From.Para then
      Result.Index := Length(Result.Para.Text);
  end;
end;

{ 0 for spaces, 1 for letters and digits, 2 for other signs }
function LetterKind(C: WideChar): Integer;
begin
  case Ord(C) of
    0..31: Result := 2;
    32, $A0, $3000: Result := 0;
    $21..$2F, $3A..$40, $5B..$5E, $60, $7B..$7E, $2010..$206F, $3001..$3020, $FF01..$FF0F: Result := 2;
  else
    Result := 1;
  end;
end;

function THwpEditor.NextWord(const From: THwpPlace; Forward: Boolean): THwpPlace;
var
  Kind: Integer;

  function KindAt(const Place: THwpPlace): Integer;
  begin
    Result := -1;
    if (Place.Para = From.Para) and (Place.Index < Length(Place.Para.Text)) then
      Result := LetterKind(Place.Para.Text[Place.Index + 1]);
  end;

  { The place before, only in this paragraph }
  function Before(const Place: THwpPlace): THwpPlace;
  begin
    Result := NextPlace(Place, False);
    if Result.Para <> Place.Para then
      Result := Place;
  end;

begin
  Result := NextPlace(From, Forward);
  if Result.Para <> From.Para then Exit;
  if Forward then
  begin
    Kind := KindAt(From);
    if Kind > 0 then
      while KindAt(Result) = Kind do
        Result := NextPlace(Result, True);
    while KindAt(Result) = 0 do
      Result := NextPlace(Result, True);
    if Result.Para <> From.Para then
      Result := HwpPlace(From.Para, Length(From.Para.Text));
    Exit;
  end;
  while (KindAt(Result) = 0) and not SamePlace(Before(Result), Result) do
    Result := Before(Result);
  Kind := KindAt(Result);
  while not SamePlace(Before(Result), Result) and (KindAt(Before(Result)) = Kind) do
    Result := Before(Result);
end;

function THwpEditor.AllParas: THwpParas;
var
  Count, I: Integer;

  procedure Walk(List: THwpList);
  var
    I, J, K: Integer;
  begin
    for I := 0 to List.Count - 1 do
    begin
      if Count = Length(Result) then
        SetLength(Result, Count * 2 + 64);
      Result[Count] := List[I];
      Inc(Count);
      for J := 0 to High(List[I].Controls) do
        for K := 0 to List[I].Controls[J].ListCount - 1 do
          Walk(List[I].Controls[J].ListAt(K));
    end;
  end;

begin
  Result := nil;
  Count := 0;
  for I := 0 to High(FDocument.Sections) do
    Walk(FDocument.Sections[I].List);
  SetLength(Result, Count);
end;

function THwpEditor.RoomOf(Para: THwpPara): Integer;
var
  Top: THwpPara;
  Section, I, J: Integer;
  Owner: THwpControl;
  Cell: THwpCell;
  Def: THwpSectionDef;
  Look: THwpParaLook;

  function Inside(Drawing: THwpDrawing): Boolean;
  var
    K: Integer;
  begin
    Result := False;
    if Drawing = nil then Exit;
    if Drawing.Text = Para.List then
    begin
      RoomOf := Drawing.Width - Drawing.TextMargins[0] - Drawing.TextMargins[1];
      Exit(True);
    end;
    for K := 0 to High(Drawing.Items) do
      if Inside(Drawing.Items[K]) then Exit(True);
  end;

begin
  Result := 0;
  Owner := Para.List.Owner;
  if Owner is THwpTable then
  begin
    Cell := THwpTable(Owner).CellOf(Para.List);
    if Cell <> nil then
      Result := Cell.Width - THwpTable(Owner).CellMargin(Cell, 0) -
        THwpTable(Owner).CellMargin(Cell, 1)
    else
      Result := THwpTable(Owner).Width;
  end
  else if Owner is THwpShape then
  begin
    if not Inside(THwpShape(Owner).Drawing) then
      Result := THwpShape(Owner).Width;
  end;
  if Result = 0 then
  begin
    Top := TopOf(Para, Section);
    Def := FDocument.Sections[Section].Def;
    Result := 42520;
    if Def <> nil then
      Result := Def.Page.PaperWidth - Def.Page.Left - Def.Page.Right;
    if Owner = nil then
      for I := Top.List.IndexOf(Top) downto 0 do
        for J := High(Top.List[I].Controls) downto 0 do
          if Top.List[I].Controls[J] is THwpColumnDef then
          begin
            with THwpColumnDef(Top.List[I].Controls[J]) do
              if Count > 1 then
                Result := (Result - Gap * (Count - 1)) div Count;
            Look := FDocument.ParaLook(Para.Look);
            Exit(Max(1000, Result - (Look.Left + Look.Right) div 2));
          end;
  end;
  Look := FDocument.ParaLook(Para.Look);
  Result := Max(1000, Result - (Look.Left + Look.Right) div 2);
end;

{ The selection }

procedure THwpEditor.Select(const Anchor, Caret: THwpPlace);

  function Sound(const Place: THwpPlace): THwpPlace;
  begin
    Result := Place;
    Result.Index := EnsureRange(Place.Index, StartOf(Place.Para), Length(Place.Para.Text));
  end;

begin
  FAnchor := Sound(Anchor);
  if SamePlace(Anchor, Caret) then
    FCaret := FAnchor
  else
    FCaret := Sound(Caret);
  FObject := nil;
  FPending := -1;
  if FDepth = 0 then
    Announce;
end;

procedure THwpEditor.PutCaret(Para: THwpPara; Index: Integer);
begin
  FCaret := HwpPlace(Para, EnsureRange(Index, StartOf(Para), Length(Para.Text)));
  FAnchor := FCaret;
  FObject := nil;
  FPending := -1;
end;

procedure THwpEditor.SelectAll;
var
  List: THwpList;
begin
  List := FCaret.Para.List;
  { In the text of the page, all sections would have to be taken. The one with the caret is what
    one can change at once. }
  Select(HwpPlace(List[0], 0), HwpPlace(List[List.Count - 1], MaxInt));
end;

procedure THwpEditor.SelectWord(const At: THwpPlace);
var
  Kind, First, Last: Integer;
begin
  Last := At.Index;
  if Last >= Length(At.Para.Text) then
    Last := Max(StartOf(At.Para), Last - UnitsBefore(At.Para, Last));
  if Last >= Length(At.Para.Text) then
  begin
    Select(At, At);
    Exit;
  end;
  if Ord(At.Para.Text[Last + 1]) < 32 then
  begin
    Select(HwpPlace(At.Para, Last), HwpPlace(At.Para, Last + At.Para.UnitsAt(Last)));
    Exit;
  end;
  Kind := LetterKind(At.Para.Text[Last + 1]);
  First := Last;
  while (First > StartOf(At.Para)) and (UnitsBefore(At.Para, First) < 8) and
    (Ord(At.Para.Text[First]) >= 32) and (LetterKind(At.Para.Text[First]) = Kind) do
    Dec(First);
  while (Last < Length(At.Para.Text)) and (Ord(At.Para.Text[Last + 1]) >= 32) and
    (LetterKind(At.Para.Text[Last + 1]) = Kind) do
    Inc(Last);
  Select(HwpPlace(At.Para, First), HwpPlace(At.Para, Last));
end;

procedure THwpEditor.SelectPara(const At: THwpPlace);
begin
  Select(HwpPlace(At.Para, 0), HwpPlace(At.Para, MaxInt));
end;

procedure THwpEditor.SelectObject(Control: THwpObject);
var
  Place: THwpPlace;
begin
  Place := HwpPlace(Control.Para, Max(0, Control.Para.PlaceOf(Control)));
  FCaret := Place;
  FAnchor := Place;
  FPending := -1;
  FObject := Control;
  if FDepth = 0 then
    Announce;
end;

function THwpEditor.HasSelection: Boolean;
begin
  Result := (FObject <> nil) or not SamePlace(FAnchor, FCaret);
end;

{ The ends in the innermost text that both are in }
function THwpEditor.RawSelection(out First, Last: THwpPlace): Boolean;
type
  TChain = array of THwpPlace;

  { From the outside to the inside }
  function ChainOf(const Place: THwpPlace): TChain;
  var
    Para: THwpPara;
    Owner: THwpControl;
  begin
    Result := [Place];
    Para := Place.Para;
    while Para.List.Owner <> nil do
    begin
      Owner := Para.List.Owner;
      Para := Owner.Para;
      Insert(HwpPlace(Para, Para.PlaceOf(Owner)), Result, 0);
    end;
  end;

var
  A, B: TChain;
  I, Order: Integer;
begin
  A := ChainOf(FAnchor);
  B := ChainOf(FCaret);
  I := 0;
  while (I < High(A)) and (I < High(B)) and (A[I].Para = B[I].Para) and (A[I].Index = B[I].Index) and
    (A[I + 1].Para.List = B[I + 1].Para.List) do
    Inc(I);
  First := A[I];
  Last := B[I];
  Result := First.Para.List = Last.Para.List;
  if not Result then Exit;
  Order := Compare(First, Last);
  if Order > 0 then
  begin
    First := B[I];
    Last := A[I];
  end;
  { What one of them is in belongs to it as a whole. }
  if (Order > 0) and (I < High(A)) or (Order <= 0) and (I < High(B)) then
    Inc(Last.Index, 8);
end;

function THwpEditor.Selection(out First, Last: THwpPlace): Boolean;
begin
  First := FCaret;
  Last := FCaret;
  if FObject <> nil then
  begin
    First := HwpPlace(FObject.Para, FObject.Para.PlaceOf(FObject));
    Last := HwpPlace(First.Para, First.Index + 8);
    Exit(True);
  end;
  Result := not SamePlace(FAnchor, FCaret) and not CellsSelected and RawSelection(First, Last);
end;

function THwpEditor.SelectedCells: THwpCellRange;
var
  Outer: array[0..1] of array of THwpCell;
  Tables: array[0..1] of array of THwpTable;
  I, J, K: Integer;
  Para: THwpPara;
  Cell: THwpCell;
  Grown: Boolean;
begin
  Result := Default(THwpCellRange);
  if FObject is THwpTable then
  begin
    Result.Table := THwpTable(FObject);
    Result.Bottom := Result.Table.RowCount - 1;
    Result.Right := Result.Table.ColCount - 1;
    Exit;
  end;
  for K := 0 to 1 do
  begin
    Outer[K] := nil;
    Tables[K] := nil;
    Para := FAnchor.Para;
    if K = 1 then Para := FCaret.Para;
    while Para.List.Owner <> nil do
    begin
      if Para.List.Owner is THwpTable then
      begin
        Cell := THwpTable(Para.List.Owner).CellOf(Para.List);
        if Cell <> nil then
        begin
          Insert(Cell, Outer[K], Length(Outer[K]));
          Insert(THwpTable(Para.List.Owner), Tables[K], Length(Tables[K]));
        end;
      end;
      Para := Para.List.Owner.Para;
    end;
  end;
  for I := 0 to High(Outer[0]) do
    for J := 0 to High(Outer[1]) do
      if (Result.Table = nil) and (Tables[0][I] = Tables[1][J]) then
      begin
        Result.Table := Tables[0][I];
        Result.Top := Min(Outer[0][I].Row, Outer[1][J].Row);
        Result.Left := Min(Outer[0][I].Col, Outer[1][J].Col);
        Result.Bottom := Max(Outer[0][I].Row + Outer[0][I].RowSpan, Outer[1][J].Row +
          Outer[1][J].RowSpan) - 1;
        Result.Right := Max(Outer[0][I].Col + Outer[0][I].ColSpan, Outer[1][J].Col +
          Outer[1][J].ColSpan) - 1;
      end;
  if Result.Table = nil then Exit;
  { Merged cells belong to it as a whole. }
  repeat
    Grown := False;
    for Cell in Result.Table.Cells do
      if (Cell.Row <= Result.Bottom) and (Cell.Row + Cell.RowSpan > Result.Top) and
        (Cell.Col <= Result.Right) and (Cell.Col + Cell.ColSpan > Result.Left) then
      begin
        Grown := Grown or (Cell.Row < Result.Top) or (Cell.Col < Result.Left) or
          (Cell.Row + Cell.RowSpan - 1 > Result.Bottom) or
          (Cell.Col + Cell.ColSpan - 1 > Result.Right);
        Result.Top := Min(Result.Top, Cell.Row);
        Result.Left := Min(Result.Left, Cell.Col);
        Result.Bottom := Max(Result.Bottom, Cell.Row + Cell.RowSpan - 1);
        Result.Right := Max(Result.Right, Cell.Col + Cell.ColSpan - 1);
      end;
  until not Grown;
end;

function THwpEditor.CellsSelected: Boolean;
begin
  Result := (FObject = nil) and (FAnchor.Para.List <> FCaret.Para.List) and SelectedCells.IsWide;
end;

function ListText(List: THwpList; First, FirstIndex, Last, LastIndex: Integer): string; forward;

{ The text of tables stands behind that of the paragraph, with a tab between cells. }
function InsideText(Para: THwpPara; First, Last: Integer): string;
var
  I, At, Row: Integer;
  Control: THwpControl;
begin
  Result := '';
  for Control in Para.Controls do
  begin
    At := Para.PlaceOf(Control);
    if (At < First) or (At >= Last) or not (Control is THwpObject) then Continue;
    Row := 0;
    for I := 0 to Control.ListCount - 1 do
    begin
      if Control is THwpTable then
        if I <= High(THwpTable(Control).Cells) then
        begin
          if THwpTable(Control).Cells[I].Row <> Row then
            Result := Result + #10
          else if I > 0 then
            Result := Result + #9;
          Row := THwpTable(Control).Cells[I].Row;
        end;
      Result := Result + ListText(Control.ListAt(I), 0, 0, MaxInt, MaxInt);
    end;
  end;
end;

function ListText(List: THwpList; First, FirstIndex, Last, LastIndex: Integer): string;
var
  I, From, Till: Integer;
  Inner: string;
begin
  Result := '';
  for I := First to Min(Last, List.Count - 1) do
  begin
    From := 0;
    Till := MaxInt;
    if I = First then From := FirstIndex;
    if I = Last then Till := LastIndex;
    if I > First then
      Result := Result + #10;
    Result := Result + List[I].PlainText(From, Till);
    Inner := InsideText(List[I], From, Till);
    if (Inner <> '') and (Result <> '') and (Result[Length(Result)] <> #10) then
      Result := Result + #10;
    Result := Result + Inner;
  end;
end;

function THwpEditor.SelectedText: string;
var
  First, Last: THwpPlace;
  Range: THwpCellRange;
  Cell: THwpCell;
  Row: Integer;
begin
  Result := '';
  if CellsSelected then
  begin
    Range := SelectedCells;
    Row := -1;
    for Cell in Range.Table.Cells do
      if Range.Holds(Cell) then
      begin
        if (Row >= 0) and (Cell.Row <> Row) then
          Result := Result + #10
        else if Row >= 0 then
          Result := Result + #9;
        Row := Cell.Row;
        Result := Result + ListText(Cell.List, 0, 0, MaxInt, MaxInt);
      end;
    Exit;
  end;
  if Selection(First, Last) then
    Result := ListText(First.Para.List, First.Para.List.IndexOf(First.Para), First.Index,
      Last.Para.List.IndexOf(Last.Para), Last.Index);
end;

{ Taking back }

{ Counts what came or went since the last part was copied. Nothing else grows between. }
procedure THwpEditor.CountPart;
begin
  if FStep.Parts = nil then Exit;
  with FStep.Parts[High(FStep.Parts)] do
  begin
    Inc(Count, FDocument.Sections[Section].List.Count - FTotal);
    FTotal := FDocument.Sections[Section].List.Count;
  end;
end;

procedure THwpEditor.CoverRange(Section, First, Last: Integer);
var
  Part: TPart;
  I: Integer;
begin
  CountPart;
  if FStep.Parts <> nil then
    if (FStep.Parts[High(FStep.Parts)].Section = Section) and
      (First >= FStep.Parts[High(FStep.Parts)].First) and
      (Last < FStep.Parts[High(FStep.Parts)].First + FStep.Parts[High(FStep.Parts)].Count) then
      Exit;
  Part.Section := Section;
  Part.First := First;
  Part.Count := Last - First + 1;
  SetLength(Part.Paras, Part.Count);
  for I := 0 to Part.Count - 1 do
    Part.Paras[I] := FDocument.Sections[Section].List[First + I].Clone;
  Insert(Part, FStep.Parts, Length(FStep.Parts));
  FTotal := FDocument.Sections[Section].List.Count;
end;

procedure THwpEditor.CoverSection(Section: Integer);
begin
  CoverRange(Section, 0, FDocument.Sections[Section].List.Count - 1);
end;

{ The lines around a cell or a box are not those of the file when what is inside grows. }
procedure THwpEditor.MarkOuter(List: THwpList);
begin
  while List.Owner <> nil do
  begin
    List.Owner.Para.LinesStale := True;
    List := List.Owner.Para.List;
  end;
end;

procedure THwpEditor.Cover(Para: THwpPara);
var
  Section, Index: Integer;
begin
  Para := TopOf(Para, Section);
  Index := Para.List.IndexOf(Para);
  CoverRange(Section, Index, Index);
end;

procedure THwpEditor.BeginEdit(Kind: THwpEditKind);
begin
  Inc(FDepth);
  if FDepth > 1 then Exit;
  FStep := Default(TStep);
  FStep.Kind := Kind;
  FStep.Anchor := PathOf(FAnchor);
  FStep.Caret := PathOf(FCaret);
  { Letters that follow each other are one step. Its copies are still those from before. }
  if (Kind <> heOther) and (FUndo <> nil) and (FRedo = nil) and SamePlace(FAnchor, FCaret) and
    (FUndo[High(FUndo)].Kind = Kind) and (FNumber = FUndo[High(FUndo)].Number) and
    (FNumber <> FSaved) and (Length(FUndo[High(FUndo)].Parts) = 1) and
    SamePlace(FLastTyping, FCaret) then
  begin
    FStep := FUndo[High(FUndo)];
    SetLength(FUndo, Length(FUndo) - 1);
    FTotal := FDocument.Sections[FStep.Parts[0].Section].List.Count;
  end;
end;

procedure THwpEditor.EndEdit;
var
  I: Integer;
begin
  Dec(FDepth);
  if FDepth > 0 then Exit;
  CountPart;
  if FStep.Parts <> nil then
  begin
    MarkOuter(FCaret.Para.List);
    ClearRedo;
    Inc(FNextNumber);
    FNumber := FNextNumber;
    FStep.Number := FNumber;
    FStep.NewAnchor := PathOf(FAnchor);
    FStep.NewCaret := PathOf(FCaret);
    if Length(FUndo) >= MaxSteps then
    begin
      FreeStep(FUndo[0]);
      for I := 1 to High(FUndo) do
        FUndo[I - 1] := FUndo[I];
      SetLength(FUndo, Length(FUndo) - 1);
    end;
    SetLength(FUndo, Length(FUndo) + 1);
    FUndo[High(FUndo)] := FStep;
    FStep := Default(TStep);
    FLastTyping := FCaret;
    Inc(FVersion);
  end;
  Announce;
end;

{ What is in the document and what is in the step change their places. }
procedure THwpEditor.Swap(var Step: TStep; Backwards: Boolean);
var
  I, J, Number: Integer;
  List: THwpList;
  Taken: THwpParas;
begin
  for Number := 0 to High(Step.Parts) do
  begin
    I := Number;
    if Backwards then
      I := High(Step.Parts) - Number;
    with Step.Parts[I] do
    begin
      List := FDocument.Sections[Section].List;
      SetLength(Taken, Count);
      for J := Count - 1 downto 0 do
        Taken[J] := List.Take(First + J);
      for J := 0 to High(Paras) do
        List.InsertAt(First + J, Paras[J]);
      Count := Length(Paras);
      Paras := Taken;
      Taken := nil;
      List.Touch;
    end;
  end;
  FObject := nil;
  FPending := -1;
  Inc(FVersion);
end;

procedure THwpEditor.Undo;
var
  Step: TStep;
begin
  if not CanUndo then Exit;
  Step := FUndo[High(FUndo)];
  SetLength(FUndo, Length(FUndo) - 1);
  Swap(Step, True);
  SetLength(FRedo, Length(FRedo) + 1);
  FRedo[High(FRedo)] := Step;
  FNumber := 0;
  if FUndo <> nil then
    FNumber := FUndo[High(FUndo)].Number;
  FAnchor := PlaceOf(Step.Anchor);
  FCaret := PlaceOf(Step.Caret);
  Announce;
end;

procedure THwpEditor.Redo;
var
  Step: TStep;
begin
  if not CanRedo then Exit;
  Step := FRedo[High(FRedo)];
  SetLength(FRedo, Length(FRedo) - 1);
  Swap(Step, False);
  SetLength(FUndo, Length(FUndo) + 1);
  FUndo[High(FUndo)] := Step;
  FNumber := Step.Number;
  FAnchor := PlaceOf(Step.NewAnchor);
  FCaret := PlaceOf(Step.NewCaret);
  Announce;
end;

function THwpEditor.CanUndo: Boolean;
begin
  Result := (FUndo <> nil) and (FDepth = 0);
end;

function THwpEditor.CanRedo: Boolean;
begin
  Result := (FRedo <> nil) and (FDepth = 0);
end;

function THwpEditor.Modified: Boolean;
begin
  Result := FNumber <> FSaved;
end;

procedure THwpEditor.MarkSaved;
begin
  FSaved := FNumber;
end;

{ Text }

{ The unit that ends the field that begins at a place, or -1 }
function THwpEditor.FieldEnd(Para: THwpPara; Index: Integer): Integer;
var
  Depth: Integer;
begin
  Depth := 0;
  Result := Index;
  while Result < Length(Para.Text) do
  begin
    if Para.ControlAt(Result) is THwpField then
      Inc(Depth)
    else if Para.Text[Result + 1] = #4 then
    begin
      Dec(Depth);
      if Depth = 0 then Exit;
    end;
    Inc(Result, Para.UnitsAt(Result));
  end;
  Result := -1;
end;

{ The field that a place is in, or -1 }
function THwpEditor.FieldStart(Para: THwpPara; Index: Integer): Integer;
var
  At, Finish: Integer;
begin
  Result := -1;
  At := 0;
  while At < Index do
  begin
    if Para.ControlAt(At) is THwpField then
    begin
      Finish := FieldEnd(Para, At);
      if Finish >= Index then
        Result := At;
    end;
    Inc(At, Para.UnitsAt(At));
  end;
end;

{ Fields go as a whole or not at all: an end that is left alone goes, too, and one whose start
  stays is put back. }
procedure THwpEditor.RemoveUnits(Para: THwpPara; First, Last: Integer);
var
  At, Finish, Look: Integer;
  Kept: UnicodeString;
  Ends: array of Integer;
  I: Integer;
begin
  First := Max(First, StartOf(Para));
  Last := Min(Last, Length(Para.Text));
  if Last <= First then Exit;
  Kept := '';
  Ends := nil;
  At := First;
  while At < Last do
  begin
    if Para.ControlAt(At) is THwpField then
    begin
      Finish := FieldEnd(Para, At);
      if Finish >= Last then
        Insert(Finish, Ends, 0);
    end
    else if (Para.Text[At + 1] = #4) and (FieldStart(Para, At) >= 0) and
      (FieldStart(Para, At) < First) then
    begin
      Kept := Kept + Copy(Para.Text, At + 1, 8);
    end;
    Inc(At, Para.UnitsAt(At));
  end;
  for I := 0 to High(Ends) do
    Para.Remove(Ends[I], 8);
  Look := Para.LookAt(First);
  Para.Remove(First, Last - First);
  if Kept <> '' then
    Para.Insert(First, Kept, Look);
end;

procedure THwpEditor.DeleteRange(const First, Last: THwpPlace);
var
  List: THwpList;
  From, Till, I, Section: Integer;
  Top: THwpPara;
begin
  List := First.Para.List;
  From := List.IndexOf(First.Para);
  Till := List.IndexOf(Last.Para);
  if List.Owner = nil then
  begin
    TopOf(First.Para, Section);
    CoverRange(Section, From, Till);
  end
  else
  begin
    Top := TopOf(First.Para, Section);
    Cover(Top);
  end;
  if From = Till then
    RemoveUnits(First.Para, First.Index, Last.Index)
  else
  begin
    RemoveUnits(First.Para, First.Index, MaxInt);
    RemoveUnits(Last.Para, 0, Last.Index);
    for I := Till - 1 downto From + 1 do
      List.Delete(I);
    First.Para.Join(Last.Para);
    List.Delete(From + 1);
  end;
  MarkOuter(List);
  PutCaret(First.Para, First.Index);
end;

procedure THwpEditor.ClearCells(const Range: THwpCellRange);
var
  Cell: THwpCell;
  I: Integer;
begin
  Cover(Range.Table.Para);
  for Cell in Range.Table.Cells do
    if Range.Holds(Cell) then
    begin
      for I := Cell.List.Count - 1 downto 1 do
        Cell.List.Delete(I);
      Cell.List[0].Remove(0, MaxInt);
      MarkOuter(Cell.List);
    end;
  Cell := Range.Table.CellAt(Range.Top, Range.Left);
  PutCaret(Cell.List[0], 0);
end;

procedure THwpEditor.DeleteSelection;
var
  First, Last: THwpPlace;
begin
  if not HasSelection then Exit;
  BeginEdit;
  try
    if CellsSelected then
      ClearCells(SelectedCells)
    else if Selection(First, Last) then
    begin
      FObject := nil;
      DeleteRange(First, Last);
    end;
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.InsertText(const Text: string);
var
  Letters, Piece: UnicodeString;
  I, Look: Integer;
  Kind: THwpEditKind;

  procedure Flush;
  begin
    if Piece = '' then Exit;
    Cover(FCaret.Para);
    FCaret.Para.Insert(FCaret.Index, Piece, Look);
    FCaret.Index := FCaret.Index + Length(Piece);
    FAnchor := FCaret;
    Piece := '';
  end;

begin
  Letters := UTF8Decode(StringReplace(Text, #13#10, #10, [rfReplaceAll]));
  if Letters = '' then Exit;
  Kind := heTyping;
  if (Length(Letters) > 2) or HasSelection or (Letters[1] < ' ') then
    Kind := heOther;
  Look := FPending;
  if Look < 0 then
    Look := FCaret.Para.LookAt(Max(StartOf(FCaret.Para), FCaret.Index - 1));
  { Text takes the look of what it stands in the place of. }
  if (FPending < 0) and HasSelection and (FObject = nil) and not CellsSelected and
    (Compare(FAnchor, FCaret) < 0) and (FAnchor.Para.List = FCaret.Para.List) then
    Look := FAnchor.Para.LookAt(FAnchor.Index);
  BeginEdit(Kind);
  try
    DeleteSelection;
    Piece := '';
    for I := 1 to Length(Letters) do
      case Ord(Letters[I]) of
        10, 13:
          begin
            Flush;
            SplitParagraph;
          end;
        9: Piece := Piece + TabUnits;
        11: Piece := Piece + #10;
        $A0: Piece := Piece + #30;
        0..8, 12, 14..31: ;
      else
        Piece := Piece + Letters[I];
      end;
    Flush;
    FPending := -1;
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SplitParagraph;
var
  Fresh, Old: THwpPara;
  Look, Next: Integer;
  AtEnd: Boolean;
begin
  BeginEdit;
  try
    DeleteSelection;
    Old := FCaret.Para;
    { An empty line ends a list. }
    if (Length(Old.Text) = StartOf(Old)) and
      (FDocument.ParaLook(Old.Look).Head in [hhBullet, hhNumber]) then
    begin
      SetList(hhNone);
      Exit;
    end;
    Cover(Old);
    AtEnd := FCaret.Index = Length(Old.Text);
    Look := Old.LookAt(Max(0, FCaret.Index - 1));
    Fresh := Old.Split(FCaret.Index);
    InsertPara(Old, Fresh);
    if AtEnd then
    begin
      Fresh.SetLook(0, 1, Look);
      if Fresh.Runs <> nil then
        Fresh.Runs[0].Look := Look;
      { Behind a heading comes plain text. }
      if (Old.Style >= 0) and (Old.Style < Length(FDocument.Styles)) then
      begin
        Next := FDocument.Styles[Old.Style].Next;
        if (Next <> Old.Style) and (Next < Length(FDocument.Styles)) then
        begin
          Fresh.Style := Next;
          Fresh.Look := FDocument.Styles[Next].ParaLook;
          if Fresh.Runs <> nil then
            Fresh.Runs[0].Look := FDocument.Styles[Next].Look;
        end;
      end;
    end;
    PutCaret(Fresh, 0);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.InsertPara(After: THwpPara; Para: THwpPara);
begin
  After.List.InsertAt(After.List.IndexOf(After) + 1, Para);
  After.List.Touch;
  MarkOuter(After.List);
end;

procedure THwpEditor.InsertBreak(const Kind: string);
begin
  if Kind = 'line' then
  begin
    InsertText(#11);
    Exit;
  end;
  { Cells and boxes have no pages. }
  if FCaret.Para.List.Owner <> nil then Exit;
  BeginEdit;
  try
    DeleteSelection;
    SplitParagraph;
    Cover(FCaret.Para);
    if Kind = 'page' then
      FCaret.Para.Breaks := FCaret.Para.Breaks or 4
    else
      FCaret.Para.Breaks := FCaret.Para.Breaks or 8;
    FCaret.Para.TouchText;
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.DeleteBack(ByWord: Boolean);
var
  To_: THwpPlace;
  List: THwpList;
  Index: Integer;
  Before, Para: THwpPara;
  Look: THwpParaLook;
begin
  if HasSelection then
  begin
    DeleteSelection;
    Exit;
  end;
  Para := FCaret.Para;
  To_ := NextPlace(FCaret, False);
  if ByWord then
    To_ := NextWord(FCaret, False);
  if To_.Para = Para then
  begin
    if (To_.Index = FCaret.Index) or IsHidden(Para, To_.Index) then Exit;
    BeginEdit(heDeleting);
    try
      { Hidden things between it and the caret stay. }
      if ByWord then
        DeleteRange(To_, FCaret)
      else
        DeleteRange(To_, HwpPlace(Para, To_.Index + Para.UnitsAt(To_.Index)));
    finally
      EndEdit;
    end;
    Exit;
  end;
  Look := FDocument.ParaLook(Para.Look);
  if Look.Head in [hhBullet, hhNumber] then
  begin
    SetList(hhNone);
    Exit;
  end;
  BeginEdit;
  try
    if Para.Breaks and 12 <> 0 then
    begin
      Cover(Para);
      Para.Breaks := Para.Breaks and not 12;
      Para.TouchText;
      Exit;
    end;
    List := Para.List;
    Index := List.IndexOf(Para);
    if Index <= 0 then Exit;
    Before := List[Index - 1];
    if List.Owner = nil then
      CoverRange(SectionOf(Para), Index - 1, Index)
    else
      Cover(Para);
    if Before.Text = '' then
    begin
      { The empty one goes, and the other keeps its look. }
      Para.Breaks := Before.Breaks;
      List.Delete(Index - 1);
      Para.TouchText;
      PutCaret(Para, 0);
    end
    else
    begin
      Index := Length(Before.Text);
      Before.Join(Para);
      List.Delete(List.IndexOf(Para));
      PutCaret(Before, Index);
    end;
    List.Touch;
    MarkOuter(List);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.DeleteForward(ByWord: Boolean);
var
  To_, From: THwpPlace;
begin
  if HasSelection then
  begin
    DeleteSelection;
    Exit;
  end;
  To_ := NextPlace(FCaret, True);
  if ByWord then
    To_ := NextWord(FCaret, True);
  if To_.Para = FCaret.Para then
  begin
    From := NextPlace(To_, False);
    if ByWord or (Compare(From, FCaret) < 0) then
      From := FCaret;
    if (To_.Index = FCaret.Index) or not ByWord and IsHidden(From.Para, From.Index) then Exit;
    BeginEdit(heDeleting);
    try
      DeleteRange(From, To_);
    finally
      EndEdit;
    end;
    Exit;
  end;
  if To_.Para.List <> FCaret.Para.List then Exit;
  BeginEdit;
  try
    DeleteRange(FCaret, HwpPlace(To_.Para, 0));
  finally
    EndEdit;
  end;
end;

{ Looks }

function THwpEditor.CaretLook: THwpLook;
var
  First, Last: THwpPlace;
begin
  if FPending >= 0 then
    Exit(FDocument.Look(FPending));
  if Selection(First, Last) then
    Exit(FDocument.Look(First.Para.LookAt(First.Index)));
  Result := FDocument.Look(FCaret.Para.LookAt(Max(StartOf(FCaret.Para), FCaret.Index - 1)));
end;

function THwpEditor.CaretParaLook: THwpParaLook;
begin
  Result := FDocument.ParaLook(FCaret.Para.Look);
end;

function THwpEditor.LookWith(Index: Integer; const Change: THwpLookChange): Integer;
var
  Look: THwpLook;
  I: THwpScript;
begin
  Look := FDocument.Look(Index);
  with Change do
    case Kind of
      hlBold: Look.SetBold(Value <> 0);
      hlItalic: Look.SetItalic(Value <> 0);
      hlUnderline:
        begin
          Look.SetUnderline(Value);
          Look.UnderlineColor := Look.Color;
        end;
      hlStrike:
        begin
          Look.SetStrike(Value <> 0);
          Look.StrikeColor := Look.Color;
        end;
      hlVertical: Look.SetVertical(Value);
      hlFont: FDocument.SetLookFont(Look, Text);
      hlSize: Look.Height := EnsureRange(Value, 100, 409600);
      hlColor:
        begin
          Look.Color := Value;
          Look.UnderlineColor := Value;
          Look.StrikeColor := Value;
        end;
      hlShade: Look.ShadeColor := Value;
      hlSpacing:
        for I := Low(I) to High(I) do
          Look.Spacings[I] := EnsureRange(Value, -50, 50);
      hlRatio:
        for I := Low(I) to High(I) do
          Look.Ratios[I] := EnsureRange(Value, 50, 200);
      hlPlain:
        { As the style of the paragraph has it }
        Look := FDocument.Look(Value);
    end;
  Result := FDocument.AddLook(Look);
end;

procedure THwpEditor.ChangeLetters(Para: THwpPara; First, Last: Integer;
  const Change: THwpLookChange; Inside: Boolean);
var
  Runs: THwpRuns;
  Each: THwpLookChange;
  Control: THwpControl;
  I, J, K, From, Till, At: Integer;
begin
  Last := Min(Last, Length(Para.Text));
  Each := Change;
  if (Each.Kind = hlPlain) and (Para.Style < Length(FDocument.Styles)) then
    Each.Value := FDocument.Styles[Para.Style].Look;
  if Para.Runs = nil then
    Para.Runs := [Default(THwpRun)];
  if Para.Text = '' then
  begin
    SetLength(Para.Runs, 1);
    Para.Runs[0].Look := LookWith(Para.Runs[0].Look, Each);
    Para.TouchText;
    Exit;
  end;
  Runs := Copy(Para.Runs);
  for I := 0 to High(Runs) do
  begin
    From := Max(First, Runs[I].Start);
    Till := Last;
    if I < High(Runs) then
      Till := Min(Last, Runs[I + 1].Start);
    if Till > From then
      Para.SetLook(From, Till, LookWith(Runs[I].Look, Each));
  end;
  Para.TouchText;
  if not Inside then Exit;
  for I := 0 to High(Para.Controls) do
  begin
    Control := Para.Controls[I];
    if not (Control is THwpTable) then Continue;
    At := Para.PlaceOf(Control);
    if (At < First) or (At >= Last) then Continue;
    for J := 0 to Control.ListCount - 1 do
      for K := 0 to Control.ListAt(J).Count - 1 do
        ChangeLetters(Control.ListAt(J)[K], 0, MaxInt, Change, True);
  end;
end;

procedure THwpEditor.FormatText(Kind: THwpLookKind; Value: Int64; const Text: string);
var
  Change: THwpLookChange;
  First, Last: THwpPlace;
  Range: THwpCellRange;
  Cell: THwpCell;
  I, From, Till: Integer;
  List: THwpList;
begin
  Change.Kind := Kind;
  Change.Value := Value;
  Change.Text := Text;
  if not HasSelection and (FCaret.Para.Text <> '') then
  begin
    if FPending < 0 then
      FPending := FCaret.Para.LookAt(Max(StartOf(FCaret.Para), FCaret.Index - 1));
    if (Kind = hlPlain) and (FCaret.Para.Style < Length(FDocument.Styles)) then
      Change.Value := FDocument.Styles[FCaret.Para.Style].Look;
    FPending := LookWith(FPending, Change);
    Announce;
    Exit;
  end;
  BeginEdit;
  try
    if CellsSelected or (FObject is THwpTable) then
    begin
      Range := SelectedCells;
      Cover(Range.Table.Para);
      for Cell in Range.Table.Cells do
        if Range.Holds(Cell) then
          for I := 0 to Cell.List.Count - 1 do
            ChangeLetters(Cell.List[I], 0, MaxInt, Change, True);
      MarkOuter(FCaret.Para.List);
      Exit;
    end;
    if not HasSelection then
    begin
      Cover(FCaret.Para);
      ChangeLetters(FCaret.Para, 0, 0, Change, False);
      Exit;
    end;
    if not Selection(First, Last) then Exit;
    List := First.Para.List;
    From := List.IndexOf(First.Para);
    Till := List.IndexOf(Last.Para);
    if List.Owner = nil then
      CoverRange(SectionOf(First.Para), From, Till)
    else
      Cover(First.Para);
    for I := From to Till do
      ChangeLetters(List[I], IfThen(I = From, First.Index, 0), IfThen(I = Till, Last.Index,
        MaxInt), Change, True);
    MarkOuter(List);
  finally
    EndEdit;
  end;
end;

{ All that a change of paragraphs is for. They are copied already. }
function THwpEditor.SelectedParas: THwpParas;
var
  First, Last: THwpPlace;
  Range: THwpCellRange;
  Cell: THwpCell;
  I, From, Till: Integer;
begin
  Result := nil;
  if CellsSelected or (FObject is THwpTable) then
  begin
    Range := SelectedCells;
    Cover(Range.Table.Para);
    for Cell in Range.Table.Cells do
      if Range.Holds(Cell) then
        for I := 0 to Cell.List.Count - 1 do
          Insert(Cell.List[I], Result, Length(Result));
    { A table that is selected itself moves with its paragraph. }
    if FObject <> nil then
      Result := [FObject.Para];
    Exit;
  end;
  if not Selection(First, Last) then
  begin
    First := FCaret;
    Last := FCaret;
  end;
  From := First.Para.List.IndexOf(First.Para);
  Till := First.Para.List.IndexOf(Last.Para);
  { The end of the selection may be before the first letter of the next one. }
  if (Till > From) and (Last.Index <= StartOf(Last.Para)) then
    Dec(Till);
  if First.Para.List.Owner = nil then
    CoverRange(SectionOf(First.Para), From, Till)
  else
    Cover(First.Para);
  SetLength(Result, Till - From + 1);
  for I := From to Till do
    Result[I - From] := First.Para.List[I];
end;

procedure THwpEditor.FormatParas(Kind: THwpParaKind; Value: Int64);
var
  Para: THwpPara;
  Look: THwpParaLook;
  Fill: THwpBorderFill;
begin
  BeginEdit;
  try
    for Para in SelectedParas do
    begin
      Look := FDocument.ParaLook(Para.Look);
      case Kind of
        hpAlign: Look.SetAlign(THwpAlign(Value));
        hpSpacing: Look.SetSpacing(hsPercent, Value);
        hpLeft: Look.Left := Max(0, Value);
        hpRight: Look.Right := Max(0, Value);
        hpIndent: Look.Indent := Value;
        hpBefore: Look.Before := Max(0, Value);
        hpAfter: Look.After := Max(0, Value);
        hpFill:
          begin
            Fill := FDocument.BorderFill(Look.BorderFill);
            Fill.Fill.Clear;
            if Value <> NoHwpColor then
              Fill.Fill.SetColor(Value);
            Look.BorderFill := FDocument.AddBorderFill(Fill);
          end;
        hpLevel: Look.SetHead(Look.Head, EnsureRange(Value, 0, 6), Look.Numbering);
      end;
      Para.Look := FDocument.AddParaLook(Look);
      Para.TouchText;
      MarkOuter(Para.List);
    end;
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SetStyle(Index: Integer);
var
  Para: THwpPara;
  I: Integer;
begin
  if (Index < 0) or (Index > High(FDocument.Styles)) then Exit;
  if FDocument.Styles[Index].Kind and 1 = 1 then
  begin
    FormatText(hlPlain, FDocument.Styles[Index].Look);
    Exit;
  end;
  BeginEdit;
  try
    for Para in SelectedParas do
    begin
      Para.Style := Index;
      Para.Look := FDocument.Styles[Index].ParaLook;
      SetLength(Para.Runs, 1);
      for I := 0 to High(Para.Runs) do
        Para.Runs[I].Look := FDocument.Styles[Index].Look;
      Para.TouchText;
      MarkOuter(Para.List);
    end;
    FPending := -1;
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SetList(Kind: THwpHead; const Sign: string);
var
  Para: THwpPara;
  Paras: THwpParas;
  Look, Before: THwpParaLook;
  Number, Index, Level: Integer;
begin
  BeginEdit;
  try
    Paras := SelectedParas;
    Number := 0;
    Level := 0;
    if Kind = hhBullet then
      Number := FDocument.AddBullet(IfThen(Sign = '', '●', Sign))
    else if Kind = hhNumber then
    begin
      { The list above goes on. }
      Index := Paras[0].List.IndexOf(Paras[0]);
      if Index > 0 then
      begin
        Before := FDocument.ParaLook(Paras[0].List[Index - 1].Look);
        if Before.Head = hhNumber then
        begin
          Number := Before.Numbering;
          Level := Before.Level;
        end;
      end;
      if Number = 0 then
        Number := FDocument.AddNumbering(DefaultHwpNumbering);
    end;
    for Para in Paras do
    begin
      Look := FDocument.ParaLook(Para.Look);
      if Look.Head = Kind then
        Level := Look.Level;
      Look.SetHead(Kind, Level, Number);
      Para.Look := FDocument.AddParaLook(Look);
      Para.TouchText;
      MarkOuter(Para.List);
    end;
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.ChangeLevel(By: Integer);
begin
  FormatParas(hpLevel, CaretParaLook.Level + By);
end;

{ Things in the text }

procedure THwpEditor.InsertControl(Control: THwpControl);
var
  Look: Integer;
begin
  BeginEdit;
  try
    { What was put in last is often still selected. It stays, with the new one behind it. }
    if FObject <> nil then
      PutCaret(FObject.Para, FObject.Para.PlaceOf(FObject) + 8);
    DeleteSelection;
    Cover(FCaret.Para);
    Look := FPending;
    if Look < 0 then
      Look := FCaret.Para.LookAt(Max(StartOf(FCaret.Para), FCaret.Index - 1));
    Control.Touched := True;
    FCaret.Para.InsertControl(FCaret.Index, Control, Look);
    PutCaret(FCaret.Para, FCaret.Index + 8);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.InsertPicture(const Data: TBytes; const Extension: string; Width,
  Height, Highest: Integer);
var
  Shape: THwpShape;
  Drawing: THwpDrawing;
  Factor: Double;
begin
  Shape := NewHwpPicture(FDocument, Data, Extension, Width, Height);
  Drawing := Shape.Drawing;
  Factor := Min(1, RoomOf(FCaret.Para) / Shape.Width);
  if Highest > 0 then
    Factor := Min(Factor, Highest / Shape.Height);
  if Factor < 1 then
  begin
    ScaleDrawing(Drawing, Factor, Factor);
    Shape.Width := Drawing.Width;
    Shape.Height := Drawing.Height;
  end;
  InsertControl(Shape);
end;

procedure THwpEditor.InsertShape(Kind: THwpDrawingKind; HasText: Boolean; Width,
  Height: Integer);
var
  Shape: THwpShape;
  Drawing: THwpDrawing;

  procedure Point(X, Y: Integer);
  begin
    SetLength(Drawing.Points, Length(Drawing.Points) + 1);
    Drawing.Points[High(Drawing.Points)].X := X;
    Drawing.Points[High(Drawing.Points)].Y := Y;
  end;

begin
  Shape := THwpShape.Create(idShape);
  { A box with text stands in the line, and what is only drawn lies over it. }
  if HasText then
    Shape.Attr := $042A2211
  else
    Shape.Attr := $046A2310;
  Shape.InstanceId := FDocument.NextInstance;
  Drawing := THwpDrawing.Create(Kind);
  Shape.Drawing := Drawing;
  Drawing.Changed := True;
  Drawing.OwnWidth := Width;
  Drawing.OwnHeight := Height;
  Drawing.Width := Width;
  Drawing.Height := Height;
  Drawing.CenterX := Width div 2;
  Drawing.CenterY := Height div 2;
  Shape.Width := Width;
  Shape.Height := Height;
  Drawing.LineWidth := 33;
  Drawing.LineAttr := $D1000041;
  if Kind <> hdLine then
    Drawing.Fill.SetColor($FFFFFF);
  case Kind of
    hdRect:
      begin
        Point(0, 0);
        Point(Width, 0);
        Point(Width, Height);
        Point(0, Height);
      end;
    hdLine:
      begin
        Point(0, 0);
        Point(Width, Height);
      end;
    hdEllipse:
      begin
        Point(Width div 2, Height div 2);
        Point(Width, Height div 2);
        Point(Width div 2, 0);
        while Length(Drawing.Points) < 7 do
          Point(0, 0);
      end;
  end;
  if HasText then
  begin
    Drawing.NeedText(Shape);
    Drawing.TextMargins[0] := 283;
    Drawing.TextMargins[1] := 283;
    Drawing.TextMargins[2] := 283;
    Drawing.TextMargins[3] := 283;
    if Drawing.Text.Count = 0 then
      Drawing.Text.Add(StylePara(0));
  end;
  BeginEdit;
  try
    InsertControl(Shape);
    if HasText then
      PutCaret(Drawing.Text[0], 0)
    else
      FObject := Shape;
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.InsertEquation(const Script: string; Width, Height, Baseline: Integer);
var
  Equation: THwpEquation;
begin
  Equation := THwpEquation.Create(idEquation);
  Equation.Attr := $0C2A2211;
  Equation.InstanceId := FDocument.NextInstance;
  Equation.Script := Script;
  Equation.FontSize := CaretLook.Height;
  Equation.Color := CaretLook.Color;
  Equation.Version := 'Equation Version 60';
  Equation.Font := 'HYhwpEQ';
  Equation.Margins[0] := 56;
  Equation.Margins[1] := 56;
  Equation.Width := Width;
  Equation.Height := Height;
  Equation.Baseline := Baseline;
  InsertControl(Equation);
end;

procedure THwpEditor.ChangeEquation(Equation: THwpEquation; const Script: string; Width, Height,
  Baseline: Integer);
begin
  BeginEdit;
  try
    Cover(Equation.Para);
    Equation.Script := Script;
    Equation.Width := Width;
    Equation.Height := Height;
    Equation.Baseline := Baseline;
    Equation.Touch;
    Equation.Para.TouchText;
    MarkOuter(Equation.Para.List);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.InsertNote(IsEndnote: Boolean);
var
  Note: THwpText;
  Para: THwpPara;
begin
  { There are no notes in notes and in headers. }
  if FCaret.Para.List.Owner is THwpText then Exit;
  Note := NewHwpNote(FDocument, IsEndnote);
  Para := Note.List[0];
  BeginEdit;
  try
    InsertControl(Note);
    PutCaret(Para, Length(Para.Text));
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.InsertPageNumber;
begin
  InsertControl(NewHwpNumber(0, #0));
end;

{ Of a section: a header, a footer or a place for numbers. Pages is -1 for any. }
function THwpEditor.FirstControl(Section: Integer; Id: LongWord; Pages: Integer): THwpControl;
var
  I: Integer;
  Control: THwpControl;
begin
  with FDocument.Sections[Section] do
    for I := 0 to List.Count - 1 do
      for Control in List[I].Controls do
        if (Control.Id = Id) and ((Pages < 0) or (Control is THwpText) and
          (THwpText(Control).Pages = Pages)) then
          Exit(Control);
  Result := nil;
end;

{ Behind what says how the section looks }
function THwpEditor.SectionHead(Section: Integer): Integer;
var
  Para: THwpPara;
begin
  Para := FDocument.Sections[Section].List[0];
  Result := 0;
  while (Para.ControlAt(Result) is THwpSectionDef) or (Para.ControlAt(Result) is THwpColumnDef) do
    Inc(Result, 8);
end;

function THwpEditor.PageNumberPlace: Integer;
var
  Control: THwpControl;
begin
  Result := 0;
  Control := FirstControl(SectionOf(FCaret.Para), idPageNumber, -1);
  if Control <> nil then
    Result := THwpCursor.Over(Control.Data).U32 shr 8 and 15;
end;

procedure THwpEditor.SetPageNumbers(Where: Integer);
var
  Section, At: Integer;
  Control: THwpControl;
  Data: THwpBytes;
  Para: THwpPara;
begin
  Section := SectionOf(FCaret.Para);
  BeginEdit;
  try
    repeat
      Control := FirstControl(Section, idPageNumber, -1);
      if Control = nil then Break;
      Para := Control.Para;
      Cover(Para);
      At := Para.PlaceOf(Control);
      Para.Remove(At, 8);
      if FCaret.Para = Para then
        PutCaret(Para, FCaret.Index - 8 * Ord(FCaret.Index > At));
    until False;
    if Where = 0 then Exit;
    Para := FDocument.Sections[Section].List[0];
    Cover(Para);
    Control := NewHwpControl(idPageNumber);
    Data.Clear;
    Data.U32(LongWord(Where) shl 8);
    Data.U16(0);
    Data.U16(0);
    Data.U16(0);
    Data.U16(Ord('-'));
    Control.Data := Data.Text;
    Control.Touched := True;
    At := SectionHead(Section);
    Para.InsertControl(At, Control, Para.LookAt(At));
    if FCaret.Para = Para then
      PutCaret(Para, FCaret.Index + 8);
  finally
    EndEdit;
  end;
end;

function LinkChange(Kind: THwpLookKind; Value: Int64): THwpLookChange;
begin
  Result.Kind := Kind;
  Result.Value := Value;
  Result.Text := '';
end;

procedure THwpEditor.InsertLink(const Address, Text: string);
var
  First, Last: THwpPlace;
  Field: THwpField;
  Look: Integer;
begin
  BeginEdit;
  try
    if CellsSelected or (FObject <> nil) then
      DeleteSelection;
    if not HasSelection then
    begin
      First := FCaret;
      InsertText(IfThen(Text = '', Address, Text));
      Last := FCaret;
    end
    else if not Selection(First, Last) or (First.Para <> Last.Para) then
      Exit;
    Cover(First.Para);
    Field := NewHwpLink(FDocument, Address);
    ChangeLetters(First.Para, First.Index, Last.Index, LinkChange(hlColor, $FF0000), False);
    ChangeLetters(First.Para, First.Index, Last.Index, LinkChange(hlUnderline, 1), False);
    Look := First.Para.LookAt(First.Index);
    First.Para.Insert(Last.Index, HwpFieldEnd(Field, FDocument.IsXml), Look);
    First.Para.InsertControl(First.Index, Field, Look);
    PutCaret(First.Para, Last.Index + 16);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SetLink(const Address: string);
var
  Para: THwpPara;
  Start, Finish: Integer;
begin
  BeginEdit;
  try
    if not HasSelection and (LinkAt(FCaret) <> '') then
    begin
      Para := FCaret.Para;
      Start := FieldStart(Para, FCaret.Index);
      Finish := FieldEnd(Para, Start);
      RemoveLink;
      { Without the start of the field }
      FAnchor := HwpPlace(Para, Start);
      FCaret := HwpPlace(Para, Finish - 8);
    end;
    InsertLink(Address, '');
  finally
    EndEdit;
  end;
end;

function THwpEditor.LinkAt(const At: THwpPlace): string;
var
  Start, I: Integer;
  Field: THwpControl;
  Text: string;
begin
  Result := '';
  Start := FieldStart(At.Para, At.Index);
  if Start < 0 then Exit;
  Field := At.Para.ControlAt(Start);
  if (Field = nil) or (Field.Id <> idFieldLink) then Exit;
  { Up to the first semicolon that is not written with a backslash }
  Text := THwpField(Field).Command;
  I := 1;
  while (I <= Length(Text)) and (Text[I] <> ';') do
  begin
    if (Text[I] = '\') and (I < Length(Text)) then
      Inc(I);
    Result := Result + Text[I];
    Inc(I);
  end;
end;

procedure THwpEditor.RemoveLink;
var
  Start, Finish: Integer;
  Para: THwpPara;
begin
  if LinkAt(FCaret) = '' then Exit;
  Para := FCaret.Para;
  BeginEdit;
  try
    Cover(Para);
    Start := FieldStart(Para, FCaret.Index);
    Finish := FieldEnd(Para, Start);
    ChangeLetters(Para, Start, Finish, LinkChange(hlColor, 0), False);
    ChangeLetters(Para, Start, Finish, LinkChange(hlUnderline, 0), False);
    Para.Remove(Finish, 8);
    Para.Remove(Start, 8);
    PutCaret(Para, FCaret.Index - 8);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.OpenHeader(Section: Integer; IsHeader: Boolean; Existing: THwpText);
var
  Text: THwpText;
  Id: LongWord;
  Para: THwpPara;
  At: Integer;
begin
  Id := idFooter;
  if IsHeader then
    Id := idHeader;
  Text := Existing;
  if Text = nil then
    Text := THwpText(FirstControl(Section, Id, 0));
  if Text <> nil then
  begin
    Para := Text.List[Text.List.Count - 1];
    Select(HwpPlace(Para, Length(Para.Text)), HwpPlace(Para, Length(Para.Text)));
    Exit;
  end;
  Text := NewHwpHeader(FDocument, Section, IsHeader, 0);
  Text.List.Add(StylePara(FDocument.StyleIndex('머리말')));
  BeginEdit;
  try
    Para := FDocument.Sections[Section].List[0];
    Cover(Para);
    At := SectionHead(Section);
    Para.InsertControl(At, Text, Para.LookAt(At));
    PutCaret(Text.List[0], 0);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.ScaleDrawing(Drawing: THwpDrawing; X, Y: Double);
var
  I: Integer;
begin
  Drawing.X := Round(Drawing.X * X);
  Drawing.Y := Round(Drawing.Y * Y);
  Drawing.Width := Max(1, Round(Drawing.Width * X));
  Drawing.Height := Max(1, Round(Drawing.Height * Y));
  Drawing.CenterX := Drawing.Width div 2;
  Drawing.CenterY := Drawing.Height div 2;
  for I := 0 to 2 do
  begin
    Drawing.Matrix[I] := Drawing.Matrix[I] * X;
    Drawing.Matrix[I + 3] := Drawing.Matrix[I + 3] * Y;
  end;
  Drawing.Changed := True;
  for I := 0 to High(Drawing.Items) do
    ScaleDrawing(Drawing.Items[I], X, Y);
end;

procedure THwpEditor.ResizeObject(Control: THwpObject; Width, Height: Integer);
begin
  Width := Max(200, Width);
  Height := Max(200, Height);
  if (Width = Control.Width) and (Height = Control.Height) then Exit;
  BeginEdit;
  try
    Cover(Control.Para);
    if (Control is THwpShape) and (THwpShape(Control).Drawing <> nil) then
      ScaleDrawing(THwpShape(Control).Drawing, Width / Max(1, Control.Width), Height /
        Max(1, Control.Height));
    Control.Width := Width;
    Control.Height := Height;
    Control.Touch;
    Control.Para.TouchText;
    MarkOuter(Control.Para.List);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.MoveObject(Control: THwpObject; ByX, ByY: Integer);
begin
  if Control.IsLetter or (ByX = 0) and (ByY = 0) then Exit;
  BeginEdit;
  try
    Cover(Control.Para);
    { Those that stand at the right or the lower end count from there. }
    if Control.HorzAlign in [2, 4] then
      ByX := -ByX;
    if Control.VertAlign in [2, 4] then
      ByY := -ByY;
    Inc(Control.OffsetX, ByX);
    Inc(Control.OffsetY, ByY);
    Control.Touch;
    Control.Para.TouchText;
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SetWrap(Control: THwpObject; Value: Integer);
const
  Wraps: array[1..4] of THwpWrap = (hwSquare, hwTopBottom, hwBehind, hwInFront);
var
  WasLetter: Boolean;
begin
  BeginEdit;
  try
    Cover(Control.Para);
    WasLetter := Control.IsLetter;
    Control.SetIsLetter(Value = 0);
    if Value > 0 then
    begin
      Control.SetWrap(Wraps[Value]);
      if WasLetter then
      begin
        { From the paragraph, where it stood }
        Control.SetBits(3, 3, 2);
        Control.SetBits(5, 7, 0);
        Control.SetBits(8, 3, 3);
        Control.SetBits(10, 7, 0);
        Control.OffsetX := 0;
        Control.OffsetY := 0;
      end;
    end;
    Control.Touch;
    Control.Para.TouchText;
    MarkOuter(Control.Para.List);
  finally
    EndEdit;
  end;
end;

{ Tables }

function THwpEditor.StylePara(Style: Integer): THwpPara;
begin
  Result := NewHwpStylePara(FDocument, Style);
end;

function THwpEditor.NewCell(Table: THwpTable; Model: THwpCell): THwpCell;
var
  Para: THwpPara;
begin
  Result := THwpCell.Create(Table);
  Result.ColSpan := 1;
  Result.RowSpan := 1;
  if Model <> nil then
  begin
    Result.Width := Model.Width;
    Result.Height := Model.Height;
    Result.Margins := Model.Margins;
    Result.BorderFill := Model.BorderFill;
    Result.ListAttr := Model.ListAttr;
    Result.Flags := Model.Flags;
    Para := Model.List[0];
    Result.List.Add(NewHwpPara(Para.Style, Para.Look, Para.LookAt(0)));
  end
  else
    Result.List.Add(NewHwpPara(FCaret.Para.Style, 0, FCaret.Para.LookAt(Max(0, FCaret.Index - 1))));
end;

procedure THwpEditor.InsertTable(Rows, Cols: Integer);
var
  Table: THwpTable;
  Border: THwpBorderFill;
  Cell: THwpCell;
  Look: THwpParaLook;
  I, J, K, Room, Plain: Integer;
begin
  Rows := EnsureRange(Rows, 1, 500);
  Cols := EnsureRange(Cols, 1, 63);
  Table := THwpTable.Create(idTable);
  Table.Attr := $082A2211;
  Table.InstanceId := FDocument.NextInstance;
  Table.TableAttr := 6;
  Table.RowCount := Rows;
  Table.ColCount := Cols;
  for I := 0 to 3 do
  begin
    Table.Margins[I] := 283;
    Table.Padding[I] := IfThen(I < 2, CellSide, CellTop);
  end;
  Border := NoHwpBorders;
  for I := 0 to 3 do
  begin
    Border.Sides[I].Kind := 1;
    Border.Sides[I].Width := 1;
  end;
  Table.BorderFill := FDocument.AddBorderFill(Border);
  Room := RoomOf(FCaret.Para) - 566;
  { The text in the cells begins at their edge, whatever the paragraph around has. }
  Look := FDocument.ParaLook(FCaret.Para.Look);
  Look.Left := 0;
  Look.Right := 0;
  Look.Indent := 0;
  Look.Before := 0;
  Look.After := 0;
  Look.SetHead(hhNone, 0, 0);
  Plain := FDocument.AddParaLook(Look);
  for I := 0 to Rows - 1 do
    for J := 0 to Cols - 1 do
    begin
      Cell := NewCell(Table, nil);
      Cell.List[0].Look := Plain;
      Cell.Row := I;
      Cell.Col := J;
      Cell.Width := Int64(Room) * (J + 1) div Cols - Int64(Room) * J div Cols;
      Cell.Height := CaretLook.Height + 2 * CellTop;
      for K := 0 to 3 do
        Cell.Margins[K] := Table.Padding[K];
      Cell.BorderFill := Table.BorderFill;
      Cell.ListAttr := 1 shl 21;
      SetLength(Table.Cells, Length(Table.Cells) + 1);
      Table.Cells[High(Table.Cells)] := Cell;
    end;
  Table.Width := Room;
  Table.Height := Rows * (CaretLook.Height + 2 * CellTop);
  BeginEdit;
  try
    InsertControl(Table);
    PutCaret(Table.Cells[0].List[0], 0);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.FinishTable(Table: THwpTable);
var
  Places, Heights: THwpInts;
  I, Sum: Integer;
begin
  Table.SortCells;
  Places := Table.ColumnPlaces;
  Table.Width := Places[High(Places)] + Table.CellSpacing * (Table.ColCount + 1);
  Heights := Table.RowHeights;
  Sum := 0;
  for I := 0 to High(Heights) do
    Inc(Sum, Heights[I]);
  Table.Height := Sum + Table.CellSpacing * (Table.RowCount + 1);
  for I := High(Table.Zones) downto 0 do
    with Table.Zones[I] do
      if (Row1 >= Table.RowCount) or (Col1 >= Table.ColCount) then
        Delete(Table.Zones, I, 1)
      else
      begin
        Table.Zones[I].Row2 := Min(Row2, Table.RowCount - 1);
        Table.Zones[I].Col2 := Min(Col2, Table.ColCount - 1);
      end;
  Table.Touch;
  Table.Para.TouchText;
  MarkOuter(Table.Para.List);
end;

procedure THwpEditor.RemoveCell(Table: THwpTable; Index: Integer);
begin
  Table.Cells[Index].Free;
  Delete(Table.Cells, Index, 1);
end;

procedure THwpEditor.InsertRow(Below: Boolean);
var
  Range: THwpCellRange;
  At, Col, I, Model: Integer;
  Cell, Fresh: THwpCell;
  Added: array of THwpCell;
begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    with Range.Table do
    begin
      At := Range.Top;
      Model := Range.Top;
      if Below then
      begin
        At := Range.Bottom + 1;
        Model := Range.Bottom;
      end;
      Added := nil;
      Col := 0;
      while Col < ColCount do
      begin
        Cell := CellAt(Model, Col);
        if Cell = nil then
        begin
          Inc(Col);
          Continue;
        end;
        if (Cell.Row < At) and (Cell.Row + Cell.RowSpan > At) then
          { It goes over the new row. }
          Inc(Cell.Height, 1282)
        else
        begin
          Fresh := NewCell(Range.Table, Cell);
          Fresh.Row := At;
          Fresh.Col := Cell.Col;
          Fresh.ColSpan := Cell.ColSpan;
          Fresh.Height := Cell.Height div Max(1, Cell.RowSpan);
          Fresh.Flags := Cell.Flags and not 4;
          SetLength(Added, Length(Added) + 1);
          Added[High(Added)] := Fresh;
        end;
        Col := Cell.Col + Cell.ColSpan;
      end;
      for Cell in Cells do
        if Cell.Row >= At then
          Inc(Cell.Row)
        else if Cell.Row + Cell.RowSpan > At then
          Inc(Cell.RowSpan);
      for I := 0 to High(Zones) do
      begin
        if Zones[I].Row1 >= At then Inc(Zones[I].Row1);
        if Zones[I].Row2 >= At then Inc(Zones[I].Row2);
      end;
      Cells := Concat(Cells, Added);
      Inc(RowCount);
    end;
    FinishTable(Range.Table);
    if Added <> nil then
      PutCaret(Added[0].List[0], 0);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.InsertColumn(Behind: Boolean);
var
  Range: THwpCellRange;
  At, Row, I, Model, Old, Left: Integer;
  Cell, Fresh: THwpCell;
  Added: array of THwpCell;
  Places: THwpInts;
begin
  Range := SelectedCells;
  if not Range.IsGiven or (Range.Table.ColCount >= 63) then Exit;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    with Range.Table do
    begin
      Places := ColumnPlaces;
      Old := Places[ColCount];
      At := Range.Left;
      Model := Range.Left;
      if Behind then
      begin
        At := Range.Right + 1;
        Model := Range.Right;
      end;
      Left := Places[Model + 1] - Places[Model];
      Added := nil;
      Row := 0;
      while Row < RowCount do
      begin
        Cell := CellAt(Row, Model);
        if Cell = nil then
        begin
          Inc(Row);
          Continue;
        end;
        if (Cell.Col < At) and (Cell.Col + Cell.ColSpan > At) then
          Inc(Cell.Width, Left)
        else
        begin
          Fresh := NewCell(Range.Table, Cell);
          Fresh.Col := At;
          Fresh.Row := Cell.Row;
          Fresh.RowSpan := Cell.RowSpan;
          Fresh.Width := Left;
          SetLength(Added, Length(Added) + 1);
          Added[High(Added)] := Fresh;
        end;
        Row := Cell.Row + Cell.RowSpan;
      end;
      for Cell in Cells do
        if Cell.Col >= At then
          Inc(Cell.Col)
        else if Cell.Col + Cell.ColSpan > At then
          Inc(Cell.ColSpan);
      for I := 0 to High(Zones) do
      begin
        if Zones[I].Col1 >= At then Inc(Zones[I].Col1);
        if Zones[I].Col2 >= At then Inc(Zones[I].Col2);
      end;
      Cells := Concat(Cells, Added);
      Inc(ColCount);
      { The table stays as wide as it was. }
      Places := ColumnPlaces;
      for I := 0 to High(Places) do
        Places[I] := Round(Places[I] * (Old / Max(1, Places[ColCount])));
      for Cell in Cells do
        Cell.Width := Places[Cell.Col + Cell.ColSpan] - Places[Cell.Col];
    end;
    FinishTable(Range.Table);
    if Added <> nil then
      PutCaret(Added[0].List[0], 0);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.DeleteTable;
var
  Range: THwpCellRange;
  At: Integer;
  Para: THwpPara;
begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  BeginEdit;
  try
    Para := Range.Table.Para;
    Cover(Para);
    At := Para.PlaceOf(Range.Table);
    Para.Remove(At, 8);
    MarkOuter(Para.List);
    PutCaret(Para, At);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.DeleteRows;
var
  Range: THwpCellRange;
  I, Count, Cut, Row: Integer;
  Cell: THwpCell;
  Heights: THwpInts;
begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  Count := Range.Bottom - Range.Top + 1;
  if Count >= Range.Table.RowCount then
  begin
    DeleteTable;
    Exit;
  end;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    with Range.Table do
    begin
      Heights := RowHeights;
      for I := High(Cells) downto 0 do
      begin
        Cell := Cells[I];
        Cut := Min(Cell.Row + Cell.RowSpan - 1, Range.Bottom) - Max(Cell.Row, Range.Top) + 1;
        if Cut >= Cell.RowSpan then
        begin
          RemoveCell(Range.Table, I);
          Continue;
        end;
        if Cut > 0 then
        begin
          for Row := Max(Cell.Row, Range.Top) to Min(Cell.Row + Cell.RowSpan - 1, Range.Bottom) do
            Cell.Height := Max(282, Cell.Height - Heights[Row]);
          Dec(Cell.RowSpan, Cut);
          if Cell.Row > Range.Top then
            Cell.Row := Range.Top;
        end
        else if Cell.Row > Range.Bottom then
          Dec(Cell.Row, Count);
      end;
      for I := 0 to High(Zones) do
      begin
        if Zones[I].Row1 > Range.Bottom then Dec(Zones[I].Row1, Count);
        if Zones[I].Row2 >= Range.Bottom then
          Zones[I].Row2 := Max(Zones[I].Row1, Zones[I].Row2 - Count);
      end;
      Dec(RowCount, Count);
    end;
    FinishTable(Range.Table);
    Cell := Range.Table.CellAt(Min(Range.Top, Range.Table.RowCount - 1), Range.Left);
    if Cell = nil then
      Cell := Range.Table.Cells[0];
    PutCaret(Cell.List[0], 0);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.DeleteColumns;
var
  Range: THwpCellRange;
  I, Count, Cut: Integer;
  Cell: THwpCell;
  Places: THwpInts;
begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  Count := Range.Right - Range.Left + 1;
  if Count >= Range.Table.ColCount then
  begin
    DeleteTable;
    Exit;
  end;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    with Range.Table do
    begin
      Places := ColumnPlaces;
      for I := High(Cells) downto 0 do
      begin
        Cell := Cells[I];
        Cut := Min(Cell.Col + Cell.ColSpan - 1, Range.Right) - Max(Cell.Col, Range.Left) + 1;
        if Cut >= Cell.ColSpan then
        begin
          RemoveCell(Range.Table, I);
          Continue;
        end;
        if Cut > 0 then
        begin
          Cell.Width := Max(200, Cell.Width - (Places[Min(Cell.Col + Cell.ColSpan,
            Range.Right + 1)] - Places[Max(Cell.Col, Range.Left)]));
          Dec(Cell.ColSpan, Cut);
          if Cell.Col > Range.Left then
            Cell.Col := Range.Left;
        end
        else if Cell.Col > Range.Right then
          Dec(Cell.Col, Count);
      end;
      for I := 0 to High(Zones) do
      begin
        if Zones[I].Col1 > Range.Right then Dec(Zones[I].Col1, Count);
        if Zones[I].Col2 >= Range.Right then
          Zones[I].Col2 := Max(Zones[I].Col1, Zones[I].Col2 - Count);
      end;
      Dec(ColCount, Count);
    end;
    FinishTable(Range.Table);
    Cell := Range.Table.CellAt(Range.Top, Min(Range.Left, Range.Table.ColCount - 1));
    if Cell = nil then
      Cell := Range.Table.Cells[0];
    PutCaret(Cell.List[0], 0);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.MergeCells;
var
  Range: THwpCellRange;
  First, Cell: THwpCell;
  I: Integer;
  Places, Heights: THwpInts;

  function IsBlank(List: THwpList): Boolean;
  begin
    Result := (List.Count = 1) and (List[0].Text = '');
  end;

begin
  Range := SelectedCells;
  if not Range.IsWide then Exit;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    Places := Range.Table.ColumnPlaces;
    Heights := Range.Table.RowHeights;
    First := Range.Table.CellAt(Range.Top, Range.Left);
    { The text of all of them comes together. }
    for I := 0 to High(Range.Table.Cells) do
    begin
      Cell := Range.Table.Cells[I];
      if not Range.Holds(Cell) or (Cell = First) or IsBlank(Cell.List) then Continue;
      if IsBlank(First.List) then
        First.List.Delete(0);
      while Cell.List.Count > 0 do
        First.List.Add(Cell.List.Take(0));
    end;
    for I := High(Range.Table.Cells) downto 0 do
      if Range.Holds(Range.Table.Cells[I]) and (Range.Table.Cells[I] <> First) then
        RemoveCell(Range.Table, I);
    First.RowSpan := Range.Bottom - Range.Top + 1;
    First.ColSpan := Range.Right - Range.Left + 1;
    First.Width := Places[Range.Right + 1] - Places[Range.Left];
    First.Height := 0;
    for I := Range.Top to Range.Bottom do
      Inc(First.Height, Heights[I]);
    for I := 0 to First.List.Count - 1 do
      First.List[I].TouchText;
    FinishTable(Range.Table);
    PutCaret(First.List[0], 0);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SplitCells(Rows, Cols: Integer);
var
  Range: THwpCellRange;
  Table: THwpTable;
  Chosen: array of THwpCell;
  Cell, Each, Fresh: THwpCell;
  I, J, Extra, Edge, Row, Col, W, H, RowSpan, ColSpan: Integer;
begin
  Range := SelectedCells;
  if not Range.IsGiven or (Rows < 1) or (Cols < 1) or (Rows * Cols = 1) then Exit;
  Table := Range.Table;
  Chosen := nil;
  for Cell in Table.Cells do
    if Range.Holds(Cell) then
      Insert(Cell, Chosen, Length(Chosen));
  if Table.ColCount + Length(Chosen) * (Cols - 1) > 255 then Exit;
  BeginEdit;
  try
    Cover(Table.Para);
    for Cell in Chosen do
    begin
      { More columns and rows than the cell goes over come in at its end. }
      Extra := Max(0, Cols - Cell.ColSpan);
      Edge := Cell.Col + Cell.ColSpan;
      if Extra > 0 then
      begin
        for Each in Table.Cells do
          if Each.Col >= Edge then
            Inc(Each.Col, Extra)
          else if Each.Col + Each.ColSpan >= Edge then
            Inc(Each.ColSpan, Extra);
        for I := 0 to High(Table.Zones) do
        begin
          if Table.Zones[I].Col1 >= Edge then Inc(Table.Zones[I].Col1, Extra);
          if Table.Zones[I].Col2 >= Edge - 1 then Inc(Table.Zones[I].Col2, Extra);
        end;
        Inc(Table.ColCount, Extra);
      end;
      Extra := Max(0, Rows - Cell.RowSpan);
      Edge := Cell.Row + Cell.RowSpan;
      if Extra > 0 then
      begin
        for Each in Table.Cells do
          if Each.Row >= Edge then
            Inc(Each.Row, Extra)
          else if Each.Row + Each.RowSpan >= Edge then
          begin
            Inc(Each.RowSpan, Extra);
            if Each <> Cell then
              Each.Height := Max(Each.Height, Rows * 1282);
          end;
        for I := 0 to High(Table.Zones) do
        begin
          if Table.Zones[I].Row1 >= Edge then Inc(Table.Zones[I].Row1, Extra);
          if Table.Zones[I].Row2 >= Edge - 1 then Inc(Table.Zones[I].Row2, Extra);
        end;
        Inc(Table.RowCount, Extra);
      end;
      Row := Cell.Row;
      Col := Cell.Col;
      W := Cell.Width;
      H := Cell.Height;
      RowSpan := Cell.RowSpan;
      ColSpan := Cell.ColSpan;
      for I := 0 to Rows - 1 do
        for J := 0 to Cols - 1 do
        begin
          Fresh := Cell;
          if I + J > 0 then
          begin
            Fresh := NewCell(Table, Cell);
            SetLength(Table.Cells, Length(Table.Cells) + 1);
            Table.Cells[High(Table.Cells)] := Fresh;
          end;
          Fresh.Row := Row + I;
          Fresh.Col := Col + J;
          { The last ones take what is left over. }
          Fresh.RowSpan := 1;
          if I = Rows - 1 then
            Fresh.RowSpan := RowSpan - I;
          Fresh.ColSpan := 1;
          if J = Cols - 1 then
            Fresh.ColSpan := ColSpan - J;
          Fresh.Width := Int64(W) * (J + 1) div Cols - Int64(W) * J div Cols;
          Fresh.Height := Max(282, H div Rows);
        end;
    end;
    for I := 0 to High(Chosen) do
      for J := 0 to Chosen[I].List.Count - 1 do
        Chosen[I].List[J].TouchText;
    FinishTable(Table);
    PutCaret(Chosen[0].List[0], 0);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.EvenColumns;
var
  Range: THwpCellRange;
  Places, Fresh: THwpInts;
  Cell: THwpCell;
  I, Total: Integer;
begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  if not Range.IsWide then
  begin
    Range.Left := 0;
    Range.Right := Range.Table.ColCount - 1;
  end;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    Places := Range.Table.ColumnPlaces;
    Fresh := Copy(Places);
    Total := Places[Range.Right + 1] - Places[Range.Left];
    for I := Range.Left to Range.Right do
      Fresh[I] := Places[Range.Left] + Int64(Total) * (I - Range.Left) div
        (Range.Right - Range.Left + 1);
    for Cell in Range.Table.Cells do
      Cell.Width := Fresh[Cell.Col + Cell.ColSpan] - Fresh[Cell.Col];
    for Cell in Range.Table.Cells do
      for I := 0 to Cell.List.Count - 1 do
        Cell.List[I].TouchText;
    FinishTable(Range.Table);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.EvenRows;
var
  Range: THwpCellRange;
  Heights: THwpInts;
  Cell: THwpCell;
  I, Total: Integer;
begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  if not Range.IsWide then
  begin
    Range.Top := 0;
    Range.Bottom := Range.Table.RowCount - 1;
  end;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    Heights := Range.Table.RowHeights;
    Total := 0;
    for I := Range.Top to Range.Bottom do
      Inc(Total, Heights[I]);
    for I := Range.Top to Range.Bottom do
      Heights[I] := Total div (Range.Bottom - Range.Top + 1);
    for Cell in Range.Table.Cells do
    begin
      Cell.Height := 0;
      for I := Cell.Row to Min(High(Heights), Cell.Row + Cell.RowSpan - 1) do
        Inc(Cell.Height, Heights[I]);
    end;
    FinishTable(Range.Table);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.MoveColumnEdge(Table: THwpTable; Col, By: Integer);
const
  Least = 1200;
var
  Places: THwpInts;
  Cell: THwpCell;
  I: Integer;
begin
  Places := Table.ColumnPlaces;
  if (Col < 0) or (Col >= Table.ColCount) then Exit;
  By := Max(By, Least - (Places[Col + 1] - Places[Col]));
  if Col < Table.ColCount - 1 then
    By := Min(By, Places[Col + 2] - Places[Col + 1] - Least);
  if By = 0 then Exit;
  BeginEdit;
  try
    Cover(Table.Para);
    Inc(Places[Col + 1], By);
    for Cell in Table.Cells do
    begin
      if (Cell.Col <> Col + 1) and (Cell.Col + Cell.ColSpan <> Col + 1) then Continue;
      Cell.Width := Places[Cell.Col + Cell.ColSpan] - Places[Cell.Col];
      for I := 0 to Cell.List.Count - 1 do
        Cell.List[I].TouchText;
    end;
    FinishTable(Table);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.MoveRowEdge(Table: THwpTable; Row, By: Integer);
var
  Heights: THwpInts;
  Cell: THwpCell;
begin
  if (By = 0) or (Row < 0) or (Row >= Table.RowCount) then Exit;
  BeginEdit;
  try
    Cover(Table.Para);
    Heights := Table.RowHeights;
    By := Max(By, 282 - Heights[Row]);
    for Cell in Table.Cells do
      if (Cell.Row = Row) and (Cell.RowSpan = 1) then
        Cell.Height := Heights[Row] + By
      else if (Cell.Row <= Row) and (Cell.Row + Cell.RowSpan > Row) then
        Cell.Height := Max(282, Cell.Height + By);
    FinishTable(Table);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SideOf(Table: THwpTable; Cell: THwpCell; Side: Integer;
  const Border: THwpBorder);
var
  Fill: THwpBorderFill;
begin
  Fill := FDocument.BorderFill(Cell.BorderFill);
  Fill.Sides[Side] := Border;
  Cell.BorderFill := FDocument.AddBorderFill(Fill);
end;

procedure THwpEditor.SetBorders(Sides: THwpSides; Kind, Width: Integer; Color: THwpColor);
var
  Range: THwpCellRange;
  Cell, Other: THwpCell;
  Border: THwpBorder;
  I: Integer;

  function Wanted(Side: Integer; IsEdge: Boolean): Boolean;
  begin
    case Sides of
      hbAll, hbNone: Result := True;
      hbOutside: Result := IsEdge;
      hbInside: Result := not IsEdge;
      hbTop: Result := IsEdge and (Side = 2);
      hbBottom: Result := IsEdge and (Side = 3);
      hbLeft: Result := IsEdge and (Side = 0);
    else
      Result := IsEdge and (Side = 1);
    end;
  end;

begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  Border.Kind := Kind;
  Border.Width := Width;
  Border.Color := Color;
  if Sides = hbNone then
    Border.Kind := 0;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    for Cell in Range.Table.Cells do
    begin
      if not Range.Holds(Cell) then Continue;
      if Wanted(0, Cell.Col = Range.Left) then SideOf(Range.Table, Cell, 0, Border);
      if Wanted(1, Cell.Col + Cell.ColSpan - 1 = Range.Right) then
        SideOf(Range.Table, Cell, 1, Border);
      if Wanted(2, Cell.Row = Range.Top) then SideOf(Range.Table, Cell, 2, Border);
      if Wanted(3, Cell.Row + Cell.RowSpan - 1 = Range.Bottom) then
        SideOf(Range.Table, Cell, 3, Border);
    end;
    { The cells around have a line of their own at the same place. }
    for I := 0 to High(Range.Table.Cells) do
    begin
      Other := Range.Table.Cells[I];
      if Range.Holds(Other) then Continue;
      if (Other.Row <= Range.Bottom) and (Other.Row + Other.RowSpan > Range.Top) then
      begin
        if (Other.Col + Other.ColSpan = Range.Left) and Wanted(0, True) then
          SideOf(Range.Table, Other, 1, Border);
        if (Other.Col = Range.Right + 1) and Wanted(1, True) then
          SideOf(Range.Table, Other, 0, Border);
      end;
      if (Other.Col <= Range.Right) and (Other.Col + Other.ColSpan > Range.Left) then
      begin
        if (Other.Row + Other.RowSpan = Range.Top) and Wanted(2, True) then
          SideOf(Range.Table, Other, 3, Border);
        if (Other.Row = Range.Bottom + 1) and Wanted(3, True) then
          SideOf(Range.Table, Other, 2, Border);
      end;
    end;
    FinishTable(Range.Table);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SetCellColor(Color: THwpColor);
var
  Range: THwpCellRange;
  Cell: THwpCell;
  Fill: THwpBorderFill;
begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    for Cell in Range.Table.Cells do
    begin
      if not Range.Holds(Cell) then Continue;
      Fill := FDocument.BorderFill(Cell.BorderFill);
      Fill.Fill.Clear;
      if Color <> NoHwpColor then
        Fill.Fill.SetColor(Color);
      Cell.BorderFill := FDocument.AddBorderFill(Fill);
    end;
    FinishTable(Range.Table);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SetCellAlign(Value: Integer);
var
  Range: THwpCellRange;
  Cell: THwpCell;
begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    for Cell in Range.Table.Cells do
      if Range.Holds(Cell) then
        Cell.SetVertAlign(Value);
    FinishTable(Range.Table);
  finally
    EndEdit;
  end;
end;

procedure THwpEditor.SetHeaderRow(Value: Boolean);
var
  Range: THwpCellRange;
  Cell: THwpCell;
begin
  Range := SelectedCells;
  if not Range.IsGiven then Exit;
  BeginEdit;
  try
    Cover(Range.Table.Para);
    for Cell in Range.Table.Cells do
      if (Cell.Row >= Range.Top) and (Cell.Row <= Range.Bottom) then
        Cell.Flags := Cell.Flags and not 4 or Ord(Value) * 4;
    if Value then
      Range.Table.TableAttr := Range.Table.TableAttr or 4;
    FinishTable(Range.Table);
  finally
    EndEdit;
  end;
end;

function THwpEditor.GoToCell(Forward: Boolean): Boolean;
var
  Range: THwpCellRange;
  Cell: THwpCell;
  I: Integer;
begin
  Range := SelectedCells;
  Result := Range.IsGiven and (FObject = nil);
  if not Result then Exit;
  Cell := Range.Table.CellAt(Range.Top, Range.Left);
  I := High(Range.Table.Cells);
  while (I > 0) and (Range.Table.Cells[I] <> Cell) do
    Dec(I);
  Inc(I, 2 * Ord(Forward) - 1);
  if I < 0 then Exit;
  if I > High(Range.Table.Cells) then
  begin
    InsertRow(True);
    Exit;
  end;
  Cell := Range.Table.Cells[I];
  Select(HwpPlace(Cell.List[0], 0), HwpPlace(Cell.List[Cell.List.Count - 1], MaxInt));
end;

{ Sections }

procedure THwpEditor.SetPage(Section: Integer; const Page: THwpPageDef);
var
  I: Integer;
  Def: THwpSectionDef;
begin
  BeginEdit;
  try
    CoverSection(Section);
    Def := FDocument.Sections[Section].Def;
    if Def = nil then Exit;
    Def.Page := Page;
    Def.Touch;
    for I := 0 to FDocument.Sections[Section].List.Count - 1 do
      FDocument.Sections[Section].List[I].TouchText;
  finally
    EndEdit;
  end;
end;

function THwpEditor.ColumnCount(Section: Integer): Integer;
var
  Control: THwpControl;
begin
  Result := 1;
  Control := FirstControl(Section, idColumns, -1);
  if Control <> nil then
    Result := Max(1, THwpColumnDef(Control).Count);
end;

procedure THwpEditor.SetColumns(Section, Count, Gap: Integer);
var
  Def: THwpColumnDef;
  Para: THwpPara;
  I: Integer;
begin
  BeginEdit;
  try
    CoverSection(Section);
    Para := FDocument.Sections[Section].List[0];
    if Para.ControlAt(8) is THwpColumnDef then
      Def := THwpColumnDef(Para.ControlAt(8))
    else
    begin
      Def := THwpColumnDef.Create(idColumns);
      I := 8 * Ord(Para.ControlAt(0) is THwpSectionDef);
      Para.InsertControl(I, Def, Para.LookAt(I));
      if FCaret.Para = Para then
        PutCaret(Para, FCaret.Index + 8);
    end;
    Def.Count := Count;
    Def.Kind := 0;
    Def.SameWidth := True;
    Def.Gap := Gap;
    Def.Widths := nil;
    Def.Gaps := nil;
    Def.Pack;
    Def.Touch;
    for I := 0 to FDocument.Sections[Section].List.Count - 1 do
      FDocument.Sections[Section].List[I].TouchText;
  finally
    EndEdit;
  end;
end;

{ Search }

{ With a sign that no text has where controls are }
function THwpEditor.LettersOf(Para: THwpPara): UnicodeString;
var
  At, Units, I: Integer;
begin
  Result := Para.Text;
  At := 0;
  while At < Length(Result) do
  begin
    Units := Para.UnitsAt(At);
    if Ord(Para.Text[At + 1]) < 32 then
      for I := 1 to Units do
        Result[At + I] := #1;
    if Para.Text[At + 1] in [#30, #31] then
      Result[At + 1] := ' ';
    Inc(At, Units);
  end;
end;

function FindIn(const Wanted, Text: UnicodeString; From: Integer): Integer;
var
  I: Integer;
begin
  { PosEx works on bytes. }
  for I := From to Length(Text) - Length(Wanted) + 1 do
    if (Text[I] = Wanted[1]) and (CompareWord(Text[I], Wanted[1], Length(Wanted)) = 0) then
      Exit(I);
  Result := 0;
end;

function THwpEditor.FindText(const Text: string; const From: THwpPlace; MatchCase,
  Backwards: Boolean; out First, Last: THwpPlace): Boolean;
var
  Paras: THwpParas;
  Wanted, Letters: UnicodeString;
  Here, I, Step, At, Found: Integer;
  Para: THwpPara;
begin
  Result := False;
  First := From;
  Last := From;
  Wanted := UTF8Decode(Text);
  if Wanted = '' then Exit;
  if not MatchCase then
    Wanted := UnicodeUpperCase(Wanted);
  Paras := AllParas;
  Here := High(Paras);
  while (Here > 0) and (Paras[Here] <> From.Para) do
    Dec(Here);
  { Around once, and to the part of the first one that was left out }
  for Step := 0 to Length(Paras) do
  begin
    if Backwards then
      I := (Here - Step + 2 * Length(Paras)) mod Length(Paras)
    else
      I := (Here + Step) mod Length(Paras);
    Para := Paras[I];
    if Para.Text = '' then Continue;
    Letters := LettersOf(Para);
    if not MatchCase then
      Letters := UnicodeUpperCase(Letters);
    Found := 0;
    if Backwards then
    begin
      At := 0;
      repeat
        At := FindIn(Wanted, Letters, At + 1);
        if (At > 0) and ((Step > 0) or (At <= From.Index)) then
          Found := At;
      until At = 0;
    end
    else
      Found := FindIn(Wanted, Letters, 1 + From.Index * Ord(Step = 0));
    if Found = 0 then Continue;
    First := HwpPlace(Para, Found - 1);
    Last := HwpPlace(Para, Found - 1 + Length(Wanted));
    Exit(True);
  end;
end;

function THwpEditor.ReplaceAll(const Text, Replacement: string; MatchCase: Boolean): Integer;
var
  Paras: THwpParas;
  Wanted, Letters, Fresh: UnicodeString;
  Places: array of Integer;
  Para: THwpPara;
  At, I, Look: Integer;
  Top, LastTop: THwpPara;
  Section: Integer;
begin
  Result := 0;
  Wanted := UTF8Decode(Text);
  Fresh := UTF8Decode(Replacement);
  if Wanted = '' then Exit;
  if not MatchCase then
    Wanted := UnicodeUpperCase(Wanted);
  BeginEdit;
  try
    Paras := AllParas;
    LastTop := nil;
    for Para in Paras do
    begin
      if Length(Para.Text) < Length(Wanted) then Continue;
      Letters := LettersOf(Para);
      if not MatchCase then
        Letters := UnicodeUpperCase(Letters);
      Places := nil;
      At := FindIn(Wanted, Letters, 1);
      while At > 0 do
      begin
        Insert(At - 1, Places, 0);
        At := FindIn(Wanted, Letters, At + Length(Wanted));
      end;
      if Places = nil then Continue;
      Top := TopOf(Para, Section);
      if Top <> LastTop then
        Cover(Para);
      LastTop := Top;
      for I := 0 to High(Places) do
      begin
        Look := Para.LookAt(Places[I]);
        Para.Remove(Places[I], Length(Wanted));
        Para.Insert(Places[I], Fresh, Look);
        Inc(Result);
      end;
      MarkOuter(Para.List);
    end;
    if Result > 0 then
      PutCaret(FCaret.Para, Min(FCaret.Index, Length(FCaret.Para.Text)));
  finally
    EndEdit;
  end;
end;

function THwpEditor.Headings: THwpHeadings;
var
  I, J, Level: Integer;
  Para: THwpPara;
  Look: THwpParaLook;
  Name, Text: string;
begin
  Result := nil;
  for I := 0 to High(FDocument.Sections) do
    for J := 0 to FDocument.Sections[I].List.Count - 1 do
    begin
      Para := FDocument.Sections[I].List[J];
      if Para.Text = '' then Continue;
      Level := 0;
      Look := FDocument.ParaLook(Para.Look);
      if Look.Head = hhOutline then
        Level := Look.Level + 1
      else if (Para.Style >= 0) and (Para.Style < Length(FDocument.Styles)) then
      begin
        Name := FDocument.Styles[Para.Style].Name;
        if (Pos('제목 ', Name) = 1) or (Pos('개요 ', Name) = 1) then
          Level := StrToIntDef(Trim(Copy(Name, 8, 3)), 0);
      end;
      if not (Level in [1..10]) then Continue;
      Text := Trim(Para.PlainText);
      if Text = '' then Continue;
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)].Para := Para;
      Result[High(Result)].Level := Level;
      Result[High(Result)].Text := Text;
    end;
end;

{ The clipboard }

{ What the looks of a document are, without its text. The pictures of these paragraphs come
  along. }
function CopyLooks(From: THwpDocument): THwpDocument;
var
  I: THwpScript;
  J: Integer;
begin
  Result := THwpDocument.Create;
  Result.IsXml := From.IsXml;
  for I := Low(I) to High(I) do
    Result.Fonts[I] := Copy(From.Fonts[I]);
  Result.BorderFills := Copy(From.BorderFills);
  Result.Looks := Copy(From.Looks);
  Result.TabDefs := Copy(From.TabDefs);
  Result.Numberings := Copy(From.Numberings);
  Result.Bullets := Copy(From.Bullets);
  Result.ParaLooks := Copy(From.ParaLooks);
  Result.Styles := Copy(From.Styles);
  Result.Binaries := Copy(From.Binaries);
  for J := 0 to High(Result.Binaries) do
    Result.Binaries[J].Data := nil;
end;

procedure TakePictures(Clip: THwpClip; From: THwpDocument);

  procedure Take(Number: Integer);
  begin
    if (Number >= 1) and (Number <= Length(Clip.Source.Binaries)) and
      (Clip.Source.Binaries[Number - 1].Data = nil) then
      Clip.Source.Binaries[Number - 1].Data := From.PictureBytes(Number);
  end;

  procedure Look(Drawing: THwpDrawing);
  var
    I: Integer;
  begin
    if Drawing = nil then Exit;
    Take(Drawing.Picture);
    if Drawing.Fill.Kinds and 2 <> 0 then
      Take(Drawing.Fill.Picture);
    for I := 0 to High(Drawing.Items) do
      Look(Drawing.Items[I]);
  end;

  procedure Walk(List: THwpList);
  var
    I, J: Integer;
    Control: THwpControl;
    Cell: THwpCell;
  begin
    for I := 0 to List.Count - 1 do
      for Control in List[I].Controls do
      begin
        if Control is THwpShape then
          Look(THwpShape(Control).Drawing);
        if Control is THwpTable then
          for Cell in THwpTable(Control).Cells do
            if From.BorderFill(Cell.BorderFill).Fill.Kinds and 2 <> 0 then
              Take(From.BorderFill(Cell.BorderFill).Fill.Picture);
        for J := 0 to Control.ListCount - 1 do
          Walk(Control.ListAt(J));
      end;
  end;

begin
  Walk(Clip.List);
end;

function THwpEditor.CopySelection: THwpClip;
var
  First, Last: THwpPlace;
  Range: THwpCellRange;
  Table: THwpTable;
  Cell: THwpCell;
  Para: THwpPara;
  I, From, Till, Low_: Integer;
begin
  Result := nil;
  if not HasSelection then Exit;
  Result := THwpClip.Create;
  Result.Source := CopyLooks(FDocument);
  if CellsSelected then
  begin
    { A table of its own with these cells }
    Range := SelectedCells;
    Table := THwpTable(Range.Table.Clone);
    for I := High(Table.Cells) downto 0 do
    begin
      Cell := Table.Cells[I];
      if Range.Holds(Cell) then
      begin
        Dec(Cell.Row, Range.Top);
        Dec(Cell.Col, Range.Left);
      end
      else
        RemoveCell(Table, I);
    end;
    Table.RowCount := Range.Bottom - Range.Top + 1;
    Table.ColCount := Range.Right - Range.Left + 1;
    Table.Zones := nil;
    Para := NewHwpPara(0, 0, 0);
    Para.InsertControl(0, Table, 0);
    Result.List.Add(Para);
    FinishTable(Table);
    Result.IsInline := True;
  end
  else if Selection(First, Last) then
  begin
    From := First.Para.List.IndexOf(First.Para);
    Till := First.Para.List.IndexOf(Last.Para);
    Result.IsInline := From = Till;
    for I := From to Till do
    begin
      Para := First.Para.List[I].Clone;
      if I = Till then
        Para.Remove(Last.Index, MaxInt div 2);
      if I = From then
      begin
        Low_ := First.Index;
        Para.Remove(0, Low_);
      end;
      Para.Tail := '';
      Para.HeaderTail := '';
      Result.List.Add(Para);
    end;
  end;
  TakePictures(Result, FDocument);
end;

{ New ids for what is in a paragraph that is there twice now. What comes from another document
  gets the numbers that its looks have here. }
procedure THwpEditor.CopyControls(Para: THwpPara; From: THwpDocument);
var
  Control: THwpControl;
  Cell: THwpCell;
  I, J: Integer;

  function FillOf(Number: Integer): Integer;
  var
    Fill: THwpBorderFill;
  begin
    Result := Number;
    if (From = nil) or (Number = 0) then Exit;
    Fill := From.BorderFill(Number);
    if Fill.Fill.Kinds and 2 <> 0 then
      Fill.Fill.Clear;
    Result := FDocument.AddBorderFill(Fill);
  end;

  procedure Change(Drawing: THwpDrawing);
  var
    K: Integer;
    Data: TBytes;
  begin
    if Drawing = nil then Exit;
    Drawing.Changed := True;
    if From <> nil then
    begin
      Data := nil;
      if (Drawing.Picture > 0) and (Drawing.Picture <= Length(From.Binaries)) then
        Data := From.Binaries[Drawing.Picture - 1].Data;
      if Data <> nil then
        Drawing.Picture := FDocument.AddPicture(Data,
          From.Binaries[Drawing.Picture - 1].Extension)
      else
        Drawing.Picture := 0;
      if Drawing.Fill.Kinds and 2 <> 0 then
        Drawing.Fill.Clear;
    end;
    for K := 0 to High(Drawing.Items) do
      Change(Drawing.Items[K]);
  end;

begin
  for Control in Para.Controls do
  begin
    if From <> nil then
    begin
      Control.Source := Default(THwpSource);
      Control.Touched := True;
    end;
    if Control is THwpObject then
    begin
      THwpObject(Control).InstanceId := FDocument.NextInstance;
      Control.Touched := True;
    end;
    if Control is THwpShape then
      Change(THwpShape(Control).Drawing);
    if (Control is THwpTable) and (From <> nil) then
    begin
      THwpTable(Control).BorderFill := FillOf(THwpTable(Control).BorderFill);
      for I := 0 to High(THwpTable(Control).Zones) do
        THwpTable(Control).Zones[I].BorderFill := FillOf(THwpTable(Control).Zones[I].BorderFill);
      for Cell in THwpTable(Control).Cells do
      begin
        Cell.BorderFill := FillOf(Cell.BorderFill);
        Cell.Source := Default(THwpSource);
        Cell.Tail := '';
      end;
    end;
    for I := 0 to Control.ListCount - 1 do
      for J := 0 to Control.ListAt(I).Count - 1 do
        AdoptPara(Control.ListAt(I)[J], From);
  end;
end;

procedure THwpEditor.AdoptPara(Para: THwpPara; From: THwpDocument);
var
  I, J: Integer;
  Look: THwpLook;
  ParaLook: THwpParaLook;
  Name: string;
  Script: THwpScript;
begin
  Para.Touched := True;
  if From <> nil then
  begin
    Para.Source := Default(THwpSource);
    Para.Marks := nil;
    Para.Tail := '';
    Para.HeaderTail := '';
    for I := 0 to High(Para.Runs) do
    begin
      Look := From.Look(Para.Runs[I].Look);
      for Script := Low(Script) to High(Script) do
        Look.Fonts[Script] := FDocument.AddFont(From.FontName(Script, Look.Fonts[Script]), Script);
      if Look.BorderFill > 0 then
        Look.BorderFill := FDocument.AddBorderFill(From.BorderFill(Look.BorderFill));
      Para.Runs[I].Look := FDocument.AddLook(Look);
    end;
    ParaLook := From.ParaLook(Para.Look);
    if ParaLook.TabDef < Length(From.TabDefs) then
      ParaLook.TabDef := FDocument.AddTabDef(From.TabDefs[ParaLook.TabDef])
    else
      ParaLook.TabDef := 0;
    if ParaLook.BorderFill > 0 then
      ParaLook.BorderFill := FDocument.AddBorderFill(From.BorderFill(ParaLook.BorderFill));
    J := ParaLook.Numbering;
    case ParaLook.Head of
      hhBullet:
        if (J > 0) and (J <= Length(From.Bullets)) then
          ParaLook.Numbering := FDocument.AddBullet(From.Bullets[J - 1].Sign);
      hhNumber:
        if (J > 0) and (J <= Length(From.Numberings)) then
        begin
          { Paragraphs of one list stay in one. }
          From.Numberings[J - 1].Levels[9].Look := $FFFFFFFF;
          I := High(FDocument.Numberings);
          while (I >= 0) and (FDocument.Numberings[I].Levels[0].Text +
            FDocument.Numberings[I].Levels[1].Text <> From.Numberings[J - 1].Levels[0].Text +
            From.Numberings[J - 1].Levels[1].Text) do
            Dec(I);
          if I < 0 then
          begin
            I := FDocument.AddNumbering(From.Numberings[J - 1]) - 1;
            for J := 0 to 9 do
              FDocument.Numberings[I].Levels[J].Look := $FFFFFFFF;
          end;
          ParaLook.Numbering := I + 1;
        end;
    end;
    Para.Look := FDocument.AddParaLook(ParaLook);
    Name := '';
    if (Para.Style >= 0) and (Para.Style < Length(From.Styles)) then
      Name := From.Styles[Para.Style].Name;
    Para.Style := Max(0, FDocument.StyleIndex(Name));
  end;
  CopyControls(Para, From);
end;

procedure THwpEditor.Paste(Clip: THwpClip);
var
  I, Index: Integer;
  Para, Last: THwpPara;
  From: THwpDocument;
  At: THwpPlace;
  Paras: THwpParas;
  Same: Boolean;

  { Looks are only added, so a document that begins with all of the others is the same. }
  function IsSame: Boolean;
  var
    J: Integer;
  begin
    Result := (Length(Clip.Source.Looks) <= Length(FDocument.Looks)) and
      (Length(Clip.Source.ParaLooks) <= Length(FDocument.ParaLooks)) and
      (Length(Clip.Source.BorderFills) <= Length(FDocument.BorderFills)) and
      (Length(Clip.Source.Binaries) <= Length(FDocument.Binaries)) and
      (Length(Clip.Source.Styles) = Length(FDocument.Styles)) and
      (Clip.Source.IsXml = FDocument.IsXml) and (Clip.Source.InfoPath = FDocument.InfoPath);
    if not Result then Exit;
    for J := 0 to High(Clip.Source.Looks) do
      if not SameLook(Clip.Source.Looks[J], FDocument.Looks[J]) then Exit(False);
    for J := 0 to High(Clip.Source.ParaLooks) do
      if not SameParaLook(Clip.Source.ParaLooks[J], FDocument.ParaLooks[J]) then Exit(False);
    for J := 0 to High(Clip.Source.BorderFills) do
      if not Clip.Source.BorderFills[J].Equals(FDocument.BorderFills[J]) then Exit(False);
    for J := 0 to High(Clip.Source.Binaries) do
      if (Clip.Source.Binaries[J].Path <> FDocument.Binaries[J].Path) or
        (Clip.Source.Binaries[J].Data <> nil) and (CompareText(Clip.Source.Binaries[J].Extension,
        FDocument.Binaries[J].Extension) <> 0) then Exit(False);
  end;

begin
  if (Clip = nil) or (Clip.List.Count = 0) then Exit;
  BeginEdit;
  try
    DeleteSelection;
    Same := IsSame;
    From := Clip.Source;
    if Same then
      From := nil;
    SetLength(Paras, Clip.List.Count);
    for I := 0 to High(Paras) do
    begin
      Paras[I] := Clip.List[I].Clone;
      AdoptPara(Paras[I], From);
    end;
    At := FCaret;
    Cover(At.Para);
    if Clip.IsInline then
    begin
      { Only the letters come, and the paragraph stays as it is. }
      Last := At.Para.Split(At.Index);
      Index := Length(At.Para.Text) + Length(Paras[0].Text);
      At.Para.Join(Paras[0]);
      Paras[0].Free;
      At.Para.Join(Last);
      Last.Free;
      PutCaret(At.Para, Index);
      MarkOuter(At.Para.List);
      Exit;
    end;
    Last := At.Para.Split(At.Index);
    Para := At.Para;
    if Para.Text = '' then
    begin
      Para.Look := Paras[0].Look;
      Para.Style := Paras[0].Style;
    end;
    Para.Join(Paras[0]);
    Paras[0].Free;
    for I := 1 to High(Paras) do
    begin
      InsertPara(Para, Paras[I]);
      Para := Paras[I];
    end;
    Index := Length(Para.Text);
    Para.Join(Last);
    Last.Free;
    PutCaret(Para, Index);
  finally
    EndEdit;
  end;
end;

end.
