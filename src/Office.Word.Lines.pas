{ The lines of a paragraph of a Word document: which letters are in each of them, and where they
  stand. All lengths are in points. }
unit Office.Word.Lines;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Vcl.Graphics, Vcl.VectorGraphics, Office.Drawio.Xml,
  Office.Word.Types, Office.Word.Styles, Office.Word.Numbering, Office.Word.Content,
  Office.Word.Document, Office.Word.Fonts;

type
  { How letters are drawn }
  TWordPen = record
    Font: string;
    { Of the letters. It says which font draws them when the document has none for them. }
    Script: TWordScript;
    Size: Double;
    Bold, Italic, Strike, DoubleStrike: Boolean;
    Color, Ground: TColor;
    { The kind of line as the file names it, or empty }
    Underline: string;
    UnderlineColor: TColor;
    { How far the letters are above the line }
    Lift: Double;
    { What is added to the width of every letter, and by how much it is stretched }
    Spacing, Stretch: Double;
    { Of a line with only this font in it }
    Ascent, Descent: Double;
    SmallCaps, AllCaps: Boolean;
    Frame: TWordBorder;
    Emphasis: string;
  end;

  { Letters that look the same, one behind the other, or a thing }
  TWordBit = record
    Kind: TWordPieceKind;
    { The number of the piece in the paragraph, or -1 for the sign of a list }
    Piece: Integer;
    { The bytes of the text of the paragraph }
    First, Size: Integer;
    { From the left edge of the column }
    X, Width: Double;
    Pen: Integer;
    { What is drawn }
    Text: string;
    { A picture that stands in the line. It belongs to the paragraph. }
    Drawing: TWordDrawing;
    Leader: TWordLeader;
  end;

  TWordLineEnd = (wnNone, wnLine, wnPage, wnColumn);

  TWordLine = record
    { The bytes of the text. Behind is where the next line begins. }
    First, Behind: Integer;
    { From the top of the paragraph. The baseline is counted from the top of the line. }
    Top, Height, Baseline: Double;
    { What must fit on the page, without the space below the letters }
    Needed: Double;
    { Where the text begins and where it ends }
    X, Finish: Double;
    Bits: array of TWordBit;
    Ending: TWordLineEnd;
  end;

  { A part of the column where something else is, from the top left corner of the paragraph }
  TWordObstacle = record
    Left, Top, Right, Bottom: Double;
    { The text goes on below. }
    WholeWidth: Boolean;
  end;
  TWordObstacles = array of TWordObstacle;

  TWordNoteMark = record
    Line: Integer;
    Id: string;
    IsEndnote: Boolean;
  end;

  TWordParaLayout = class
  private
    FDrawings: TObjectList;
    FKey: string;
  public
    Look: TWordParaResult;
    Pens: array of TWordPen;
    Lines: array of TWordLine;
    Height: Double;
    { The space around the paragraph }
    Before, After: Double;
    { In points }
    Left, Right: Double;
    { Its widest word, and the whole text in one line }
    WidestWord, OneLine: Double;
    Notes: array of TWordNoteMark;
    { Drawings that do not stand in the line, but begin in this paragraph }
    Anchors: array of TWordDrawing;
    IsHidden: Boolean;
    constructor Create;
    destructor Destroy; override;
    { The line with the caret at this place }
    function LineOf(Offset: Integer; AtEnd: Boolean = False): Integer;
  end;

  { The width of a text in points }
  TWordMeasureEvent = function(const Pen: TWordPen; const Text: string): Double of object;
  { What a number that changes with the page shows. Empty for what is in the file. }
  TWordFieldEvent = function(const Name: string): string of object;

  { What the lines need to know about the place of a paragraph }
  TWordLineContext = record
    Room: Double;
    { Of the section, in twips }
    Grid, GridLetter: Integer;
    { The number of the first note in the paragraph, or the one of the note that it is in }
    FirstNote, FirstEndnote, NoteNumber: Integer;
    Obstacles: TWordObstacles;
    OnField: TWordFieldEvent;
  end;

  TWordLiner = class
  private
    FDocument: TWordDocument;
    FMeasure: TVectorCanvas;
    FOnMeasure: TWordMeasureEvent;
    FShowsChanges: Boolean;
    { wfLatin until it is known }
    FEastScript: TWordScript;
    FWidths: TFPHashList;
    procedure ClearWidths;
    function EastScript: TWordScript;
  public
    constructor Create(ADocument: TWordDocument);
    destructor Destroy; override;
    { The lines belong to the paragraph, or to the caller when Shared is False. }
    function Place(Story: TWordStory; Para: Integer; const Context: TWordLineContext;
      Shared: Boolean = True): TWordParaLayout;
    function WidthOf(const Pen: TWordPen; const Text: string): Double;
    { How far from the start of the line a byte is }
    function XOf(Layout: TWordParaLayout; Line, Offset: Integer): Double;
    function OffsetAt(Layout: TWordParaLayout; Line: Integer; X: Double): Integer;
    { Makes a pen from the look of letters }
    function PenOf(const Look: TWordRunResult; EastAsian: Boolean): TWordPen;
    property Document: TWordDocument read FDocument;
    property OnMeasure: TWordMeasureEvent read FOnMeasure write FOnMeasure;
    { Deleted text is shown, and new text is marked. }
    property ShowsChanges: Boolean read FShowsChanges write FShowsChanges;
  end;

const
  HighlightNames: array[0..14] of string = ('yellow', 'green', 'cyan', 'magenta', 'blue', 'red',
    'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray',
    'lightGray', 'black');
  HighlightColors: array[0..14] of LongWord = ($FFFF00, $00FF00, $00FFFF, $FF00FF, $0000FF,
    $FF0000, $000080, $008080, $008000, $800080, $800000, $808000, $808080, $C0C0C0, $000000);
  InsertedColor = TColor($9C5A1F);
  DeletedColor = TColor($2A28C6);

{ The color of six hex digits. Default for "auto" and for what is no color. }
function WordColor(const Text: string; Default: TColor): TColor;
{ The color with the name that a file has for a highlight }
function WordHighlight(const Name: string; Default: TColor): TColor;
procedure SetWordFont(Canvas: TVectorCanvas; const Pen: TWordPen);
function LettersOf(const Text: string): Integer;

implementation

uses
  Math;

type
  TPartKind = (pkWord, pkSpace, pkTab, pkEnd, pkThing);

  { What stays together in a line }
  TPart = record
    Kind: TPartKind;
    Ending: TWordLineEnd;
    Piece, First, Size, Pen: Integer;
    { The space that goes before it, between Latin and East Asian letters }
    Gap, Width: Double;
    { A line may begin here. }
    CanBreak: Boolean;
    { Every letter takes a part of the space of a justified line. }
    Wide: Boolean;
    PieceKind: TWordPieceKind;
    Text: string;
    Drawing: TWordDrawing;
    Leader: TWordLeader;
  end;

function WordColor(const Text: string; Default: TColor): TColor;
var
  Value: Integer;
begin
  Result := Default;
  if IsHexColor(Text) and TryStrToInt('$' + Text, Value) then
    Result := TColor(((Value and $FF) shl 16) or (Value and $FF00) or (Value shr 16 and $FF));
end;

function WordHighlight(const Name: string; Default: TColor): TColor;
var
  I: Integer;
begin
  Result := WordColor(Name, Default);
  for I := 0 to High(HighlightNames) do
    if SameText(HighlightNames[I], Name) then
      Result := WordColor(IntToHex(HighlightColors[I], 6), Default);
end;

procedure SetWordFont(Canvas: TVectorCanvas; const Pen: TWordPen);
var
  Style: TFontStyles;
begin
  Style := [];
  if Pen.Bold then
    Include(Style, fsBold);
  if Pen.Italic then
    Include(Style, fsItalic);
  Canvas.Font.Style := Style;
  Canvas.Font.Color := Pen.Color;
  Canvas.Font.Name := ScreenFont(Pen.Font, Pen.Script);
  Canvas.FontSize := Pen.Size;
end;

function LettersOf(const Text: string): Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 1 to Length(Text) do
    if Ord(Text[I]) and $C0 <> $80 then
      Inc(Result);
end;

function UpperText(const Text: string): string;
begin
  Result := UTF8Encode(UnicodeUpperCase(UTF8Decode(Text)));
end;

{ Letters that a line may end before or behind }
function IsWide(Code: LongWord): Boolean;
begin
  Result := (Code >= $1100) and ((Code <= $11FF) or ((Code >= $2E80) and (Code <= $D7FF)) or
    ((Code >= $F900) and (Code <= $FAFF)) or ((Code >= $FE30) and (Code <= $FE4F)) or
    ((Code >= $FF00) and (Code <= $FFEF)) or ((Code >= $1F300) and (Code <= $3FFFF)));
end;

{ They stay with the letter before them. }
function IsCloser(Code: LongWord): Boolean;
begin
  case Code of
    Ord('!'), Ord(')'), Ord(','), Ord('.'), Ord(':'), Ord(';'), Ord('?'), Ord(']'), Ord('}'),
    Ord('%'), Ord(''''), Ord('"'), $A2, $B0, $B7, $2019, $201D, $2026, $2030, $2032, $2033,
    $2103, $3001, $3002, $3005, $3009, $300B, $300D, $300F, $3011, $3015, $3017, $301E, $FF01,
    $FF05, $FF09, $FF0C, $FF0E, $FF1A, $FF1B, $FF1F, $FF3D, $FF5D:
      Result := True;
  else
    Result := False;
  end;
end;

{ And these with the one behind them }
function IsOpener(Code: LongWord): Boolean;
begin
  case Code of
    Ord('('), Ord('['), Ord('{'), Ord('$'), $A3, $A5, $2018, $201C, $3008, $300A, $300C, $300E,
    $3010, $3014, $3016, $301D, $FF04, $FF08, $FF3B, $FF5B, $FFE1, $FFE5, $FFE6:
      Result := True;
  else
    Result := False;
  end;
end;

function IsLatinLetter(Code: LongWord): Boolean;
begin
  Result := (Code >= Ord('A')) and (Code <= Ord('Z')) or (Code >= Ord('a')) and
    (Code <= Ord('z')) or (Code >= $C0) and (Code <= $24F) and (Code <> $D7) and (Code <> $F7);
end;

function IsDigit(Code: LongWord): Boolean;
begin
  Result := (Code >= Ord('0')) and (Code <= Ord('9'));
end;

{ Letters with a gap to Latin ones }
function HasGap(Code: LongWord): Boolean;
begin
  Result := IsWide(Code) and not ((Code >= $3000) and (Code <= $303F)) and (Code <> $30FB) and
    not ((Code >= $FF00) and (Code <= $FFEF)) and (Code < $1F000);
end;

{ TWordParaLayout }

constructor TWordParaLayout.Create;
begin
  inherited Create;
  FDrawings := TObjectList.Create(True);
end;

destructor TWordParaLayout.Destroy;
begin
  FDrawings.Free;
  inherited;
end;

function TWordParaLayout.LineOf(Offset: Integer; AtEnd: Boolean): Integer;
begin
  for Result := 0 to High(Lines) do
    if (Offset < Lines[Result].Behind) or AtEnd and (Offset = Lines[Result].Behind) and
      (Offset > Lines[Result].First) then
      Exit;
  Result := High(Lines);
end;

{ TWordLiner }

constructor TWordLiner.Create(ADocument: TWordDocument);
begin
  inherited Create;
  FDocument := ADocument;
  FMeasure := TVectorCanvas.Create(nil);
  FWidths := TFPHashList.Create;
  FShowsChanges := True;
end;

destructor TWordLiner.Destroy;
begin
  ClearWidths;
  FWidths.Free;
  FMeasure.Free;
  inherited;
end;

procedure TWordLiner.ClearWidths;
var
  I: Integer;
begin
  for I := 0 to FWidths.Count - 1 do
    Dispose(PDouble(FWidths[I]));
  FWidths.Clear;
end;

function TWordLiner.WidthOf(const Pen: TWordPen; const Text: string): Double;
var
  Key, Shown, Small: string;
  Known: PDouble;
  At, Size: Integer;
  Part: TWordPen;
begin
  if Text = '' then
    Exit(0);
  if Pen.AllCaps or Pen.SmallCaps then
  begin
    Part := Pen;
    Part.AllCaps := False;
    Part.SmallCaps := False;
    if Pen.AllCaps then
      Exit(WidthOf(Part, UpperText(Text)));
    { Small letters are the large ones, only smaller. }
    Result := 0;
    At := 1;
    while At <= Length(Text) do
    begin
      Size := CharLength(Text, At);
      Shown := Copy(Text, At, Size);
      Small := UpperText(Shown);
      Part.Size := Pen.Size;
      if Small <> Shown then
        Part.Size := Pen.Size * 0.8;
      Result := Result + WidthOf(Part, Small);
      Inc(At, Size);
    end;
    Exit;
  end;
  Known := nil;
  Key := '';
  { A hash list takes no long names. }
  if Length(Text) < 120 then
  begin
    Key := Chr(33 + Ord(Pen.Bold) + 2 * Ord(Pen.Italic) + 4 * Ord(Pen.Script)) + IntToStr(Round(Pen.Size * 100)) +
      Copy(Pen.Font, 1, 90) + #1 + Text;
    Known := FWidths.Find(Key);
  end;
  if Known <> nil then
    Result := Known^
  else
  begin
    if Assigned(FOnMeasure) then
      Result := FOnMeasure(Pen, Text)
    else
    begin
      SetWordFont(FMeasure, Pen);
      Result := FMeasure.TextWidth(Text);
    end;
    if Key <> '' then
    begin
      { So many different words are more than a document needs. }
      if FWidths.Count > 200000 then
        ClearWidths;
      New(Known);
      Known^ := Result;
      FWidths.Add(Key, Known);
    end;
  end;
  Result := Result * Pen.Stretch;
  if Pen.Spacing <> 0 then
    Result := Max(0, Result + Pen.Spacing * LettersOf(Text));
end;

function ScriptOfDocument(Document: TWordDocument): TWordScript;
var
  I, At: Integer;
  Code: LongWord;
  Text: string;
begin
  Result := wfKorean;
  for I := 0 to Min(500, Document.Body.Count) - 1 do
  begin
    Text := Document.Body.Text(I);
    At := 1;
    while At <= Length(Text) do
    begin
      Code := CodePointAt(Text, At);
      if IsHangul(Code) then
        Exit(wfKorean);
      { Chinese letters are in the texts of all three languages. }
      if (Code >= $3041) and (Code <= $30FA) then
        Result := wfJapanese
      else if (Code >= $4E00) and (Code <= $9FFF) and (Result = wfKorean) then
        Result := wfChinese;
      Inc(At, CharLength(Text, At));
    end;
  end;
end;

{ Which East Asian letters the document has. It is asked for once, so that a document does not
  change its fonts while someone writes in it. }
function TWordLiner.EastScript: TWordScript;
begin
  if FEastScript = wfLatin then
    FEastScript := ScriptOfDocument(Document);
  Result := FEastScript;
end;

function TWordLiner.PenOf(const Look: TWordRunResult; EastAsian: Boolean): TWordPen;
var
  Factor: Double;
  Shade: Integer;
begin
  Result := Default(TWordPen);
  with Look.Look do
  begin
    if Look.Complex and (Cs <> '') then
      Result.Font := Cs
    else if EastAsian and (EastAsia <> '') then
      Result.Font := EastAsia
    else
      Result.Font := Ascii;
    if Result.Font = '' then
      Result.Font := 'Times New Roman';
    if EastAsian then
      Result.Script := EastScript;
    Result.Size := Max(1, Size / 2);
    Result.Bold := Has(wrBold);
    Result.Italic := Has(wrItalic);
    Result.Strike := Has(wrStrike);
    Result.DoubleStrike := Has(wrDoubleStrike);
    Result.Ground := WordHighlight(Highlight, WordColor(Shading, clNone));
    Result.Color := WordColor(Color, clNone);
    if Result.Color = clNone then
    begin
      Result.Color := clBlack;
      { On a dark ground letters without a color are white. }
      if Result.Ground <> clNone then
      begin
        Shade := (Result.Ground and $FF) * 30 + (Result.Ground shr 8 and $FF) * 59 +
          (Result.Ground shr 16 and $FF) * 11;
        if Shade < 6000 then
          Result.Color := clWhite;
      end;
    end;
    if HasUnderline then
      Result.Underline := Underline;
    Result.UnderlineColor := WordColor(UnderlineColor, Result.Color);
    Result.Spacing := Spacing / 20;
    Result.Stretch := 1;
    if (wrScale in Given) and (Scale > 0) then
      Result.Stretch := Scale / 100;
    Result.Lift := Position / 2;
    Result.AllCaps := Caps = wcAll;
    Result.SmallCaps := Caps = wcSmall;
    Result.Frame := Border;
    Result.Emphasis := Emphasis;
    Factor := WordLineFactor(Result.Font);
    Result.Descent := WordDescent(Result.Font) * Result.Size;
    Result.Ascent := Factor * Result.Size - Result.Descent;
    if Vertical <> wvBaseline then
    begin
      if Vertical = wvSuperscript then
        Result.Lift := Result.Lift + Result.Size * 0.35
      else
        Result.Lift := Result.Lift - Result.Size * 0.14;
      Result.Size := Result.Size * 0.65;
    end;
  end;
end;

type
  { Makes the lines of one paragraph }
  TParaWork = class
  public
    Liner: TWordLiner;
    Story: TWordStory;
    Content: TWordContent;
    Context: TWordLineContext;
    Layout: TWordParaLayout;
    Place: TWordTablePlace;
    Parts: array of TPart;
    PartCount: Integer;
    { The letter before the next one }
    Last: LongWord;
    Notes, Endnotes: Integer;
    { The last run that was looked at }
    LastRPr: TXmlNode;
    LastLook: TWordRunResult;
    HasLook: Boolean;
    MarkPen: Integer;
    Marker: TWordMarker;
    MarkerPen: Integer;
    MarkerWidth: Double;
    function AddPen(const Pen: TWordPen): Integer;
    function LookOf(Run: TXmlNode): TWordRunResult;
    function AddPart(Kind: TPartKind; Piece, First, Size, Pen: Integer): Integer;
    procedure AddText(Piece: Integer; const Text: string; First: Integer;
      const Look: TWordRunResult; IsReal: Boolean);
    procedure AddPiece(Index: Integer);
    procedure MarkChange(var Look: TWordRunResult; Change: TWordChange);
    procedure SplitPart(Index: Integer; Room: Double);
    procedure MeasureWhole;
    procedure BreakLines;
    procedure FinishLine(var Line: TWordLine; First, Behind: Integer; const Xs: array of Double;
      Room: Double; IsLast: Boolean; NextTop: Double);
    procedure SizeLine(var Line: TWordLine; First, Behind: Integer);
    procedure PlaceMarker(var X: Double);
    procedure Run;
  end;

function TParaWork.AddPen(const Pen: TWordPen): Integer;
begin
  Result := Length(Layout.Pens);
  SetLength(Layout.Pens, Result + 1);
  Layout.Pens[Result] := Pen;
end;

function TParaWork.LookOf(Run: TXmlNode): TWordRunResult;
var
  RPr: TXmlNode;
begin
  RPr := nil;
  if Run <> nil then
    RPr := Run.Child('w:rPr');
  if not HasLook or (RPr <> LastRPr) then
  begin
    LastLook := Liner.Document.Styles.ResolveRun(RPr, Layout.Look, Place);
    LastRPr := RPr;
    HasLook := True;
  end;
  Result := LastLook;
end;

function TParaWork.AddPart(Kind: TPartKind; Piece, First, Size, Pen: Integer): Integer;
begin
  if PartCount = Length(Parts) then
    SetLength(Parts, PartCount * 2 + 16);
  Result := PartCount;
  Inc(PartCount);
  Parts[Result] := Default(TPart);
  Parts[Result].Kind := Kind;
  Parts[Result].Piece := Piece;
  Parts[Result].First := First;
  Parts[Result].Size := Size;
  Parts[Result].Pen := Pen;
end;

{ New text is underlined and deleted text is crossed out, both in a color of their own. }
procedure TParaWork.MarkChange(var Look: TWordRunResult; Change: TWordChange);
begin
  if not Liner.ShowsChanges or (Change = wcgNone) then Exit;
  Include(Look.Look.Given, wrColor);
  if Change = wcgInserted then
  begin
    Look.Look.Color := '1F5A9C';
    Include(Look.Look.Given, wrUnderline);
    Look.Look.Underline := 'single';
    Look.Look.UnderlineColor := '';
  end
  else
  begin
    Look.Look.Color := 'C6282A';
    Look.Look.SetSwitch(wrStrike, True);
  end;
end;

{ IsReal is False for a text that stands for one sign in the paragraph. }
procedure TParaWork.AddText(Piece: Integer; const Text: string; First: Integer;
  const Look: TWordRunResult; IsReal: Boolean);
var
  Pens: array[Boolean] of Integer;
  At, Size, Start, Part, Index: Integer;
  Code: LongWord;
  EastAsian, StartsEast, CanBreak, StartCan, IsStart: Boolean;
  Gap: Double;
  Para: TWordParaLook;

  function PenFor(EastAsian: Boolean): Integer;
  var
    Pen: TWordPen;
  begin
    if Pens[EastAsian] < 0 then
    begin
      Pen := Liner.PenOf(Look, EastAsian);
      if Context.GridLetter <> 0 then
        Pen.Spacing := Pen.Spacing + Context.GridLetter / 20;
      Pens[EastAsian] := AddPen(Pen);
    end;
    Result := Pens[EastAsian];
  end;

  procedure Close(Behind: Integer);
  begin
    if Start >= Behind then Exit;
    Part := AddPart(pkWord, Piece, First, 0, PenFor(StartsEast));
    if IsReal then
    begin
      Parts[Part].First := First + Start;
      Parts[Part].Size := Behind - Start;
    end
    else
      Parts[Part].Size := Length(ObjectSign);
    Parts[Part].Text := Copy(Text, Start + 1, Behind - Start);
    Parts[Part].CanBreak := StartCan;
    Parts[Part].Gap := Gap;
    Parts[Part].Wide := StartsEast and (LettersOf(Parts[Part].Text) = 1) and
      not IsHangul(CodePointAt(Parts[Part].Text, 1));
    Parts[Part].PieceKind := wkText;
    if not IsReal then
      Parts[Part].PieceKind := Content.Pieces[Piece].Kind;
    Parts[Part].Width := Liner.WidthOf(Layout.Pens[Parts[Part].Pen], Parts[Part].Text);
    Start := Behind;
    Gap := 0;
  end;

begin
  Para := Layout.Look.Look;
  Pens[False] := -1;
  Pens[True] := -1;
  At := 0;
  Start := 0;
  StartsEast := False;
  StartCan := False;
  Gap := 0;
  while At < Length(Text) do
  begin
    Size := CharLength(Text, At + 1);
    Code := CodePointAt(Text, At + 1);
    if Code = 32 then
    begin
      Close(At);
      Index := At;
      while (Index < Length(Text)) and (Text[Index + 1] = ' ') do
        Inc(Index);
      Part := AddPart(pkSpace, Piece, First + At, Index - At, PenFor(IsWide(Last) and
        (Look.Look.EastAsia <> '')));
      Parts[Part].Text := StringOfChar(' ', Index - At);
      Parts[Part].Width := Liner.WidthOf(Layout.Pens[Parts[Part].Pen], Parts[Part].Text);
      if not IsReal then
      begin
        Parts[Part].First := First;
        Parts[Part].Size := 0;
      end;
      At := Index;
      Start := At;
      Last := 32;
      Continue;
    end;
    EastAsian := IsEastAsian(Code) and not Look.Complex;
    { A line may begin with this letter. }
    if Last = 0 then
      CanBreak := False
    else if Last = 32 then
      CanBreak := True
    else if IsCloser(Code) or IsOpener(Last) then
      CanBreak := False
    else if IsHangul(Code) and IsHangul(Last) then
      CanBreak := not (wpWordWrap in Para.IsOn)
    else if IsWide(Code) or IsWide(Last) then
      { A Korean word goes on with its letters and numbers. }
      CanBreak := not (IsHangul(Code) or IsHangul(Last)) or not (wpWordWrap in Para.IsOn) and
        not (IsLatinLetter(Last) or IsLatinLetter(Code) or IsDigit(Last) or IsDigit(Code))
    else
      CanBreak := (Last = Ord('-')) and not IsDigit(Code) or (Last = $2013) or (Last = $2014) or
        (Last = $AD) or (Last = $200B);
    IsStart := CanBreak or (EastAsian <> StartsEast) or
      { Every wide letter is on its own, so that a line can be stretched between them. }
      EastAsian and not IsHangul(Code);
    if IsStart then
      Close(At);
    if At = Start then
    begin
      StartsEast := EastAsian;
      StartCan := CanBreak;
      if (HasGap(Last) and IsLatinLetter(Code) or HasGap(Code) and IsLatinLetter(Last)) and
        (wpSpaceDE in Para.IsOn) or (HasGap(Last) and IsDigit(Code) or HasGap(Code) and
        IsDigit(Last)) and (wpSpaceDN in Para.IsOn) then
        Gap := Look.Look.Size / 2 / 4;
    end;
    Inc(At, Size);
    Last := Code;
  end;
  Close(At);
end;

procedure TParaWork.AddPiece(Index: Integer);
var
  Piece: TWordPiece;
  Look: TWordRunResult;
  Part, Number: Integer;
  Drawing: TWordDrawing;
  Text: string;
begin
  Piece := Content.Pieces[Index];
  if (Piece.Change = wcgDeleted) and not Liner.ShowsChanges then Exit;
  Look := LookOf(Piece.Run);
  if wrVanish in Look.Look.IsOn then Exit;
  MarkChange(Look, Piece.Change);
  case Piece.Kind of
    wkText:
      AddText(Index, Copy(Content.Text, Piece.Start + 1, Piece.Count), Piece.Start, Look, True);
    wkTab:
      begin
        Part := AddPart(pkTab, Index, Piece.Start, Piece.Count, AddPen(Liner.PenOf(Look,
          False)));
        Parts[Part].CanBreak := True;
        Last := 32;
      end;
    wkBreak, wkPageBreak, wkColumnBreak:
      begin
        Part := AddPart(pkEnd, Index, Piece.Start, Piece.Count, AddPen(Liner.PenOf(Look,
          False)));
        Parts[Part].PieceKind := Piece.Kind;
        Parts[Part].Ending := wnLine;
        if Piece.Kind = wkPageBreak then
          Parts[Part].Ending := wnPage
        else if Piece.Kind = wkColumnBreak then
          Parts[Part].Ending := wnColumn;
        Last := 0;
      end;
    wkDrawing:
      begin
        Drawing := TWordDrawing.Create(Content.Atoms[Piece.FirstAtom].Item);
        Drawing.Start := Piece.Start;
        Layout.FDrawings.Add(Drawing);
        if not Drawing.Inline then
        begin
          SetLength(Layout.Anchors, Length(Layout.Anchors) + 1);
          Layout.Anchors[High(Layout.Anchors)] := Drawing;
          Exit;
        end;
        Part := AddPart(pkThing, Index, Piece.Start, Piece.Count, AddPen(Liner.PenOf(Look,
          False)));
        Parts[Part].PieceKind := wkDrawing;
        Parts[Part].Drawing := Drawing;
        Parts[Part].Width := Drawing.Width;
        Parts[Part].CanBreak := Last <> 0;
        Last := $4E00;
      end;
    wkNote:
      begin
        Text := Piece.Show;
        if Text = '' then
        begin
          Number := Context.NoteNumber;
          if Story.Kind = wtBody then
            if Content.Atoms[Piece.FirstAtom].Item.Name = 'w:endnoteReference' then
            begin
              Number := Context.FirstEndnote + Endnotes;
              Inc(Endnotes);
            end
            else
            begin
              Number := Context.FirstNote + Notes;
              Inc(Notes);
            end;
          Text := IntToStr(Number);
          if Content.Atoms[Piece.FirstAtom].Item.Name = 'w:endnoteReference' then
            Text := FormatWordNumber(Number, 'lowerRoman');
        end;
        if Look.Look.Vertical = wvBaseline then
          Look.Look.Vertical := wvSuperscript;
        AddText(Index, Text, Piece.Start, Look, False);
      end;
    wkField:
      begin
        Text := '';
        if Assigned(Context.OnField) then
          Text := Context.OnField(Piece.Font);
        if Text = '' then
          Text := Piece.Show;
        if Text = '' then
          Text := '1';
        AddText(Index, Text, Piece.Start, Look, False);
      end;
    wkSymbol, wkCheck, wkFormula, wkOther:
      if Piece.Show <> '' then
      begin
        if Piece.Kind = wkFormula then
        begin
          Look.Look.Ascii := 'Cambria Math';
          Look.Look.SetSwitch(wrItalic, True);
        end;
        AddText(Index, Piece.Show, Piece.Start, Look, False);
      end;
  end;
end;

{ A word that is wider than the line }
procedure TParaWork.SplitPart(Index: Integer; Room: Double);
var
  At, Size, Next: Integer;
  Rest: TPart;
  I: Integer;
begin
  if (Parts[Index].Kind <> pkWord) or (LettersOf(Parts[Index].Text) < 2) or
    (Parts[Index].PieceKind <> wkText) then Exit;
  At := CharLength(Parts[Index].Text, 1);
  repeat
    Size := CharLength(Parts[Index].Text, At + 1);
    Next := At + Size;
    if (Next >= Length(Parts[Index].Text)) or (Liner.WidthOf(Layout.Pens[Parts[Index].Pen],
      Copy(Parts[Index].Text, 1, Next)) > Room) then Break;
    At := Next;
  until False;
  Rest := Parts[Index];
  Rest.Text := Copy(Rest.Text, At + 1, MaxInt);
  Inc(Rest.First, At);
  Dec(Rest.Size, At);
  Rest.Gap := 0;
  Rest.CanBreak := True;
  Rest.Width := Liner.WidthOf(Layout.Pens[Rest.Pen], Rest.Text);
  SetLength(Parts[Index].Text, At);
  Parts[Index].Size := At;
  Parts[Index].Width := Liner.WidthOf(Layout.Pens[Rest.Pen], Parts[Index].Text);
  AddPart(pkWord, 0, 0, 0, 0);
  for I := PartCount - 1 downto Index + 2 do
    Parts[I] := Parts[I - 1];
  Parts[Index + 1] := Rest;
end;

{ The widths for tables that take them from their text }
procedure TParaWork.MeasureWhole;
var
  I: Integer;
  Word, Line: Double;
begin
  Word := 0;
  Line := 0;
  for I := 0 to PartCount - 1 do
  begin
    if Parts[I].CanBreak or (Parts[I].Kind in [pkSpace, pkEnd]) then
      Word := 0;
    if Parts[I].Kind = pkEnd then
      Line := 0
    else
    begin
      if Parts[I].Kind = pkTab then
        Line := Line + 36
      else
        Line := Line + Parts[I].Gap + Parts[I].Width;
      if Parts[I].Kind <> pkSpace then
        Word := Word + Parts[I].Width;
    end;
    Layout.WidestWord := Max(Layout.WidestWord, Word);
    Layout.OneLine := Max(Layout.OneLine, Line);
  end;
  Line := Layout.Left + Layout.Right;
  Layout.WidestWord := Layout.WidestWord + Line;
  Layout.OneLine := Layout.OneLine + Line + Max(0, Layout.Look.Look.First / 20);
  if Marker.Given then
    Layout.OneLine := Layout.OneLine + MarkerWidth;
end;

{ The height of a line, from what is in it }
procedure TParaWork.SizeLine(var Line: TWordLine; First, Behind: Integer);
var
  I: Integer;
  Ascent, Descent, Natural, Pitch, Single, Rule: Double;
  HasInk: Boolean;
  Look: TWordParaLook;

  procedure Take(Index: Integer);
  var
    Pen: TWordPen;
  begin
    Pen := Layout.Pens[Index];
    Ascent := Max(Ascent, Pen.Ascent + Pen.Lift * Ord(Pen.Size > Pen.Ascent * 0.7));
    Descent := Max(Descent, Pen.Descent - Min(0, Pen.Lift));
  end;

begin
  Ascent := 0;
  Descent := 0;
  HasInk := False;
  for I := First to Behind - 1 do
    if Parts[I].Drawing <> nil then
    begin
      Ascent := Max(Ascent, Parts[I].Drawing.Height);
      HasInk := True;
    end
    else if Parts[I].Kind = pkWord then
    begin
      Take(Parts[I].Pen);
      HasInk := True;
    end;
  { An empty line is as high as its first sign, or the one at the end of the paragraph. }
  if not HasInk then
    if First < Behind then
      Take(Parts[First].Pen)
    else
      Take(MarkPen);
  if (Line.First = 0) and Marker.Given and (MarkerPen >= 0) and (MarkerWidth > 0) then
    Ascent := Max(Ascent, Layout.Pens[MarkerPen].Ascent);
  Natural := Ascent + Descent;
  Look := Layout.Look.Look;
  Pitch := 0;
  if (Context.Grid > 0) and (wpSnap in Look.IsOn) then
    Pitch := Context.Grid / 20;
  Single := Natural;
  if Pitch > 0 then
    Single := Ceil(Natural / Pitch - 0.02) * Pitch;
  Rule := Look.Line / 20;
  Line.Baseline := Ascent;
  if (wpLine in Look.Given) and (Look.LineRule = wlExact) and (Look.Line > 0) then
  begin
    Line.Height := Rule;
    if Rule >= Natural then
      Line.Baseline := Ascent + (Rule - Natural) * 0.8
    else
      Line.Baseline := Rule - Descent * Rule / Natural;
    Line.Needed := Rule;
  end
  else if (wpLine in Look.Given) and (Look.LineRule = wlAtLeast) then
  begin
    if Look.Line = 0 then
      Single := Natural;
    Line.Height := Max(Rule, Single);
    Line.Baseline := Line.Height - Descent - (Single - Natural) / 2 * Ord(Rule <= Single);
    Line.Needed := Line.Height;
  end
  else
  begin
    Rule := 1;
    if (wpLine in Look.Given) and (Look.Line > 0) then
      Rule := Look.Line / 240;
    if Pitch > 0 then
    begin
      Line.Height := Max(Rule * Pitch, Single);
      Line.Baseline := (Single - Natural) / 2 + Ascent;
    end
    else
    begin
      { A picture does not grow with the space between the lines. }
      Line.Height := Natural * Rule;
      if HasInk and (Ascent > 60) and (Rule > 1) then
        Line.Height := Natural + (Rule - 1) * (Layout.Pens[MarkPen].Ascent +
          Layout.Pens[MarkPen].Descent);
      if Rule < 1 then
        Line.Baseline := Ascent * Rule;
    end;
    Line.Needed := Min(Line.Height, Line.Baseline + Descent);
  end;
end;

procedure TParaWork.PlaceMarker(var X: Double);
var
  Advance, Start: Double;
  Width: Double;
begin
  if not Marker.Given or (Marker.Level = nil) then Exit;
  Start := X;
  Width := MarkerWidth;
  if Marker.Level.Align = waRight then
    Start := Start - Width
  else if Marker.Level.Align = waCenter then
    Start := Start - Width / 2;
  case Marker.Level.Suffix of
    wxNothing: X := Start + Width;
    wxSpace: X := Start + Width + Liner.WidthOf(Layout.Pens[MarkPen], ' ');
  else
    Advance := MarkerAdvance(Start * 20, Width * 20, Layout.Left * 20,
      Liner.Document.DefaultTab, Layout.Look.Look.Tabs) / 20;
    if Advance > 0 then
      X := Start + Advance
    else
      X := Layout.Left;
  end;
end;

{ Puts the parts of a line where they belong. Xs is where each of them begins. }
procedure TParaWork.FinishLine(var Line: TWordLine; First, Behind: Integer;
  const Xs: array of Double; Room: Double; IsLast: Boolean; NextTop: Double);
var
  I, Inked, Count, LastTab: Integer;
  Free, Shift, Extra, Finish: Double;
  Bit: TWordBit;
  Part: TPart;
  Align: TWordAlign;

  procedure Add(const Bit: TWordBit);
  begin
    SetLength(Line.Bits, Length(Line.Bits) + 1);
    Line.Bits[High(Line.Bits)] := Bit;
  end;

  function IsChance(Index: Integer): Boolean;
  begin
    Result := (Index > LastTab) and (Index < Inked) and ((Parts[Index].Kind = pkSpace) or
      Parts[Index].Wide or Parts[Index + 1].Wide and (Parts[Index].Kind = pkWord));
  end;

begin
  { Space at the end does not count. }
  Inked := Behind - 1;
  while (Inked >= First) and (Parts[Inked].Kind in [pkSpace, pkEnd]) do
    Dec(Inked);
  Finish := Line.X;
  if Inked >= First then
    Finish := Xs[Inked - First] + Parts[Inked].Width;
  Free := Room - Finish;
  Shift := 0;
  Extra := 0;
  Align := Layout.Look.Align;
  LastTab := First - 1;
  for I := First to Inked do
    if Parts[I].Kind = pkTab then
      LastTab := I;
  if Free > 0 then
    case Align of
      waCenter: Shift := Free / 2;
      waRight: Shift := Free;
      waJustify, waDistribute:
        if (Align = waDistribute) or not IsLast and (Line.Ending = wnNone) then
        begin
          Count := 0;
          for I := First to Inked - 1 do
            if IsChance(I) then
              Inc(Count);
          if Count > 0 then
            Extra := Free / Count;
        end;
    end;
  if (Line.First = 0) and Marker.Given and (MarkerPen >= 0) and (Marker.Text <> '') then
  begin
    Bit := Default(TWordBit);
    Bit.Piece := -1;
    Bit.Pen := MarkerPen;
    Bit.Text := Marker.Text;
    Bit.Width := MarkerWidth;
    Bit.X := Layout.Left + Layout.Look.Look.First / 20 + Shift;
    if Marker.Level.Align = waRight then
      Bit.X := Bit.X - MarkerWidth
    else if Marker.Level.Align = waCenter then
      Bit.X := Bit.X - MarkerWidth / 2;
    Add(Bit);
  end;
  for I := First to Behind - 1 do
  begin
    Part := Parts[I];
    if Part.Kind = pkEnd then Continue;
    Bit := Default(TWordBit);
    Bit.Kind := Part.PieceKind;
    if Part.Kind = pkTab then
    begin
      Bit.Kind := wkTab;
      Bit.Leader := Part.Leader;
    end;
    Bit.Piece := Part.Piece;
    Bit.First := Part.First;
    Bit.Size := Part.Size;
    Bit.X := Xs[I - First] + Shift;
    Bit.Width := Part.Width;
    Bit.Pen := Part.Pen;
    Bit.Text := Part.Text;
    Bit.Drawing := Part.Drawing;
    if Line.Bits <> nil then
      with Line.Bits[High(Line.Bits)] do
        if (Extra = 0) and (Bit.Piece = Piece) and (Bit.Pen = Pen) and (Bit.Kind = wkText) and
          (Kind = wkText) and (Abs(X + Width - Bit.X) < 0.01) and
          (Layout.Pens[Pen].Spacing = 0) and (First + Size = Bit.First) then
        begin
          Text := Text + Bit.Text;
          Inc(Size, Bit.Size);
          Width := Width + Bit.Width;
          Continue;
        end;
    Add(Bit);
    if (Extra > 0) and (I < Inked) and IsChance(I) then
      Shift := Shift + Extra;
  end;
  Line.X := Line.X + Shift * Ord(Align in [waCenter, waRight]);
  Line.Finish := Finish + Shift;
end;

procedure TParaWork.BreakLines;
var
  Line: TWordLine;
  At, Next, I, Count: Integer;
  X, Wanted, Top, LineLeft, LineRight, FirstX, MarkerX: Double;
  Xs: array of Double;
  { The tab that waits for what is behind it }
  TabAt: Integer;
  TabX, TabStop, Segment, Lead: Double;
  TabKind: TWordTabKind;
  HasInk, Ended: Boolean;
  Look: TWordParaLook;

  { Finds the free part of the line. It can begin further down. }
  procedure FindRoom;
  var
    I: Integer;
    Tall, L, R: Double;
    Moved: Boolean;
    Obstacle: TWordObstacle;
  begin
    Tall := Layout.Pens[MarkPen].Ascent + Layout.Pens[MarkPen].Descent;
    repeat
      Moved := False;
      L := Layout.Left;
      R := Context.Room - Layout.Right;
      for I := 0 to High(Context.Obstacles) do
      begin
        Obstacle := Context.Obstacles[I];
        if (Obstacle.Top >= Top + Tall) or (Obstacle.Bottom <= Top + 0.01) or
          (Obstacle.Right <= L) or (Obstacle.Left >= R) then Continue;
        if not Obstacle.WholeWidth then
          if Obstacle.Left - L > R - Obstacle.Right then
            R := Obstacle.Left
          else
            L := Obstacle.Right;
        { There must be an inch for the text. }
        if Obstacle.WholeWidth or (R - L < Min(72, Context.Room - Layout.Left -
          Layout.Right)) then
        begin
          Top := Obstacle.Bottom;
          Moved := True;
          Break;
        end;
      end;
    until not Moved;
    LineLeft := L;
    LineRight := Max(R, L + 1);
  end;

  { The next place where a tab ends }
  procedure FindStop(X: Double; out Stop: Double; out Kind: TWordTabKind;
    out Leader: TWordLeader);
  var
    Tab: TWordTab;
    Step: Double;
  begin
    Kind := wtLeft;
    Leader := wdNone;
    for Tab in Look.Tabs do
      if not (Tab.Kind in [wtClear, wtBar]) and (Tab.Pos / 20 > X + 0.01) then
      begin
        { The indent of the first line is a stop too. }
        if (Look.First < 0) and (Layout.Left > X + 0.01) and (Layout.Left < Tab.Pos / 20) then
          Break;
        Stop := Tab.Pos / 20;
        Kind := Tab.Kind;
        Leader := Tab.Leader;
        if (Stop > LineRight) and (Kind <> wtLeft) then
          Stop := LineRight;
        Exit;
      end;
    if (Look.First < 0) and (Layout.Left > X + 0.01) then
    begin
      Stop := Layout.Left;
      Exit;
    end;
    Step := Max(1, Liner.Document.DefaultTab / 20);
    Stop := (Floor((X + 0.01) / Step) + 1) * Step;
  end;

  { Where the text is after a tab with these widths behind it }
  function BehindTab(Segment, Lead: Double): Double;
  begin
    case TabKind of
      wtRight: Result := TabStop - Segment;
      wtCenter: Result := TabStop - Segment / 2;
      wtDecimal: Result := TabStop - Lead;
    else
      Result := TabStop;
    end;
    Result := Max(TabX, Result);
  end;

  function PointIn(const Text: string): Integer;
  begin
    Result := Pos('.', Text);
    if Result = 0 then
      Result := Pos(',', Text);
  end;

  procedure AddLine(Behind: Integer; IsLast: Boolean);
  var
    I: Integer;
  begin
    Line.Behind := Length(Content.Text);
    for I := Behind to PartCount - 1 do
    begin
      Line.Behind := Parts[I].First;
      Break;
    end;
    Line.Top := Top;
    Line.X := FirstX;
    SizeLine(Line, At, Behind);
    FinishLine(Line, At, Behind, Xs, LineRight, IsLast, 0);
    Top := Top + Line.Height;
    SetLength(Layout.Lines, Length(Layout.Lines) + 1);
    Layout.Lines[High(Layout.Lines)] := Line;
  end;

begin
  Look := Layout.Look.Look;
  At := 0;
  Top := 0;
  Ended := False;
  repeat
    Line := Default(TWordLine);
    if (At > 0) and (At < PartCount) then
      Line.First := Parts[At].First
    else if At > 0 then
      Line.First := Length(Content.Text);
    FindRoom;
    X := LineLeft;
    if At = 0 then
    begin
      X := X + Look.First / 20;
      MarkerX := X;
      PlaceMarker(MarkerX);
      X := MarkerX;
    end;
    FirstX := X;
    Count := 0;
    TabAt := -1;
    Segment := 0;
    Lead := -1;
    HasInk := False;
    I := At;
    while I < PartCount do
    begin
      if Parts[I].Kind = pkEnd then
      begin
        SetLength(Xs, Count + 1);
        Xs[Count] := X;
        Line.Ending := Parts[I].Ending;
        Inc(I);
        Break;
      end;
      if Parts[I].Kind = pkTab then
      begin
        FindStop(X, TabStop, TabKind, Parts[I].Leader);
        { A tab without any room begins a new line. }
        if (TabKind = wtLeft) and (TabStop > LineRight + 0.01) and HasInk and
          (X > LineLeft) then
          if TabStop > LineRight + Max(36, Liner.Document.DefaultTab / 20) then
            TabStop := LineRight
          else
            Break;
        TabX := X;
        TabAt := Count;
        Segment := 0;
        Lead := -1;
        SetLength(Xs, Count + 1);
        Xs[Count] := X;
        X := BehindTab(0, 0);
        Parts[I].Width := X - TabX;
        Inc(Count);
        Inc(I);
        HasInk := True;
        Continue;
      end;
      { What must stay together }
      Next := I;
      Wanted := 0;
      repeat
        if Parts[Next].Kind <> pkSpace then
          Wanted := Wanted + Parts[Next].Gap * Ord(Next > At) + Parts[Next].Width;
        Inc(Next);
      until (Next >= PartCount) or Parts[Next].CanBreak or (Parts[Next].Kind in [pkEnd, pkTab])
        or (Parts[Next - 1].Kind = pkSpace);
      if TabAt >= 0 then
      begin
        if BehindTab(Segment + Wanted, IfThen(Lead >= 0, Lead, Segment + Wanted)) + Segment +
          Wanted > LineRight + 0.05 then
          if HasInk and (Parts[I].Kind <> pkSpace) and (TabKind = wtLeft) then Break;
      end
      else if (X + Wanted > LineRight + 0.05) and (Parts[I].Kind <> pkSpace) then
      begin
        if HasInk then Break;
        { It has the line for itself, and is cut where it does not fit. }
        while Next > I + 1 do
        begin
          if X + Parts[I].Width > LineRight + 0.05 then Break;
          Parts[I + 1].CanBreak := True;
          Next := I + 1;
        end;
        if X + Parts[I].Width > LineRight + 0.05 then
          SplitPart(I, LineRight - X);
        Next := I + 1;
        HasInk := True;
      end;
      while I < Next do
      begin
        if Count > 0 then
          X := X + Parts[I].Gap;
        SetLength(Xs, Count + 1);
        Xs[Count] := X;
        if TabAt >= 0 then
        begin
          if (TabKind = wtDecimal) and (Lead < 0) and (PointIn(Parts[I].Text) > 0) then
            Lead := Segment + Liner.WidthOf(Layout.Pens[Parts[I].Pen], Copy(Parts[I].Text, 1,
              PointIn(Parts[I].Text) - 1));
          Segment := Segment + Parts[I].Width;
          { The tab becomes smaller while the text behind it grows. }
          Wanted := BehindTab(Segment, IfThen(Lead >= 0, Lead, Segment));
          Parts[At + TabAt].Width := Wanted - TabX;
          for Next := TabAt + 1 to Count do
          begin
            Xs[Next] := Wanted;
            Wanted := Wanted + Parts[At + Next].Width;
          end;
          Next := I + 1;
          X := Wanted;
        end
        else
          X := X + Parts[I].Width;
        if Parts[I].Kind <> pkSpace then
          HasInk := True;
        Inc(Count);
        Inc(I);
      end;
    end;
    Ended := I >= PartCount;
    AddLine(I, Ended);
    { After a break of the line there is one more line, but not after one of the page. }
    if Ended and (Line.Ending = wnLine) then
    begin
      At := PartCount;
      Ended := False;
      if Line.First = Length(Content.Text) then Break;
      Continue;
    end;
    At := I;
  until Ended;
  Layout.Height := Top;
end;

procedure TParaWork.Run;
var
  I: Integer;
  Mark: TWordRunResult;
  Pen: TWordPen;
  Look: TWordParaLook;
  Note: TWordNoteMark;
  Item: TXmlNode;
  Offset: Integer;
begin
  Look := Layout.Look.Look;
  Mark := Liner.Document.Styles.ResolveRun(ChildOf(Content.PPr, 'w:rPr'), Layout.Look, Place,
    True);
  ResolveCharIndents(Layout.Look.Look, Mark.Look.Size * 10,
    Liner.Document.Styles.NormalSize * 10);
  Look := Layout.Look.Look;
  Layout.Left := Look.Left / 20;
  Layout.Right := Look.Right / 20;
  if wpBidi in Look.IsOn then
  begin
    Layout.Left := Look.Right / 20;
    Layout.Right := Look.Left / 20;
  end;
  { There is always some room for the text. }
  if Layout.Left + Layout.Right > Context.Room - 6 then
    Layout.Right := Min(Layout.Right, 0);
  if Layout.Left > Context.Room - 6 then
    Layout.Left := Max(0, Context.Room - 36);
  Layout.Before := Layout.Look.SpaceBefore / 20;
  Layout.After := Layout.Look.SpaceAfter / 20;
  Pen := Liner.PenOf(Mark, (Mark.Look.Ascii = '') and (Mark.Look.EastAsia <> ''));
  MarkPen := AddPen(Pen);
  MarkerPen := -1;
  if Marker.Given and (Marker.Level <> nil) then
  begin
    Mark.Look.Apply(Marker.Level.Run);
    { A line below the mark is not one below the sign. }
    if not (wrUnderline in Marker.Level.Run.Given) then
      Mark.Look.Underline := 'none';
    Pen := Liner.PenOf(Mark, (Marker.Text <> '') and IsEastAsian(CodePointAt(Marker.Text, 1)));
    MarkerPen := AddPen(Pen);
    MarkerWidth := Liner.WidthOf(Pen, Marker.Text);
  end;
  for I := 0 to High(Content.Pieces) do
    AddPiece(I);
  Layout.IsHidden := (PartCount = 0) and (Layout.Anchors = nil) and
    (wrVanish in Mark.Look.IsOn);
  if Layout.IsHidden then
  begin
    SetLength(Layout.Lines, 1);
    Layout.Lines[0] := Default(TWordLine);
    Layout.Lines[0].Behind := Length(Content.Text);
    Exit;
  end;
  BreakLines;
  MeasureWhole;
  if Story.Kind <> wtBody then Exit;
  for I := 0 to High(Content.Pieces) do
    if Content.Pieces[I].Kind = wkNote then
    begin
      Item := Content.Atoms[Content.Pieces[I].FirstAtom].Item;
      Note.Id := Item.Attribute('w:id');
      Note.IsEndnote := Item.Name = 'w:endnoteReference';
      Offset := Content.Pieces[I].Start;
      Note.Line := Layout.LineOf(Offset);
      SetLength(Layout.Notes, Length(Layout.Notes) + 1);
      Layout.Notes[High(Layout.Notes)] := Note;
    end;
end;

function TWordLiner.Place(Story: TWordStory; Para: Integer; const Context: TWordLineContext;
  Shared: Boolean): TWordParaLayout;
var
  Work: TParaWork;
  Content: TWordContent;
  Key: string;
  Marker: TWordMarker;
  Cell: TWordCell;
  Part: TWordTablePart;
  I: Integer;
begin
  Content := Story.Content(Para);
  Marker := FDocument.Marker(Story, Para);
  Cell := Story.CellOf(Para);
  Key := '';
  { What is laid out around something is never the same again. }
  if Shared and (Context.Obstacles = nil) then
  begin
    Key := Format('%d %.2f %d %d %d %s', [FDocument.LookVersion, Context.Room, Context.Grid,
      Context.GridLetter, Ord(FShowsChanges), Marker.Text]);
    if Cell <> nil then
    begin
      Key := Key + ' ' + IntToStr(PtrUInt(Cell.Table.Style)) + ' ';
      for Part in Cell.Parts do
        Key := Key + Chr(Ord('a') + Ord(Part));
    end;
    for I := 0 to High(Content.Pieces) do
      if Content.Pieces[I].Kind = wkNote then
      begin
        Key := Key + ' ' + IntToStr(Context.FirstNote) + ' ' + IntToStr(Context.FirstEndnote) +
          ' ' + IntToStr(Context.NoteNumber);
        Break;
      end;
    if (Content.Layout <> nil) and (TWordParaLayout(Content.Layout).FKey = Key) then
      Exit(TWordParaLayout(Content.Layout));
  end;
  Result := TWordParaLayout.Create;
  Result.FKey := Key;
  if Shared then
  begin
    Content.Layout.Free;
    Content.Layout := Result;
  end;
  Work := TParaWork.Create;
  try
    Work.Liner := Self;
    Work.Story := Story;
    Work.Content := Content;
    Work.Context := Context;
    Work.Layout := Result;
    Work.Marker := Marker;
    Work.Place := FDocument.TablePlace(Cell);
    Result.Look := FDocument.ParaLook(Story, Para);
    Work.Run;
  finally
    Work.Free;
  end;
end;

{ The bytes that the first letters of a text take }
function BytesOfLetters(const Text: string; Letters: Integer): Integer;
begin
  Result := 0;
  while (Letters > 0) and (Result < Length(Text)) do
  begin
    Inc(Result, CharLength(Text, Result + 1));
    Dec(Letters);
  end;
end;

function TWordLiner.XOf(Layout: TWordParaLayout; Line, Offset: Integer): Double;
var
  Bit: TWordBit;
begin
  Result := Layout.Lines[Line].X;
  for Bit in Layout.Lines[Line].Bits do
  begin
    if Bit.Piece < 0 then Continue;
    if Offset <= Bit.First then
    begin
      if Offset = Bit.First then
        Result := Bit.X;
      Exit;
    end;
    if (Offset < Bit.First + Bit.Size) and (Bit.Kind = wkText) then
      Exit(Bit.X + WidthOf(Layout.Pens[Bit.Pen], Copy(Bit.Text, 1, Offset - Bit.First)));
    Result := Bit.X + Bit.Width;
  end;
end;

function TWordLiner.OffsetAt(Layout: TWordParaLayout; Line: Integer; X: Double): Integer;
var
  Bit: TWordBit;
  At, Size: Integer;
  Before, Behind: Double;
  Last: TWordLine;
begin
  Last := Layout.Lines[Line];
  Result := Last.First;
  for Bit in Last.Bits do
  begin
    if Bit.Piece < 0 then Continue;
    if X < Bit.X then Exit;
    if X < Bit.X + Bit.Width then
    begin
      if Bit.Kind <> wkText then
      begin
        Result := Bit.First;
        if X > Bit.X + Bit.Width / 2 then
          Inc(Result, Bit.Size);
        Exit;
      end;
      At := 0;
      Before := 0;
      while At < Length(Bit.Text) do
      begin
        Size := CharLength(Bit.Text, At + 1);
        Behind := WidthOf(Layout.Pens[Bit.Pen], Copy(Bit.Text, 1, At + Size));
        if X - Bit.X < (Before + Behind) / 2 then
          Exit(Bit.First + At);
        Inc(At, Size);
        Before := Behind;
      end;
      Exit(Bit.First + Bit.Size);
    end;
    Result := Bit.First + Bit.Size;
  end;
  { Space at the end of a line belongs to it, but the caret stays in it. }
  if (Result >= Last.Behind) and (Line < High(Layout.Lines)) and (Last.Bits <> nil) then
  begin
    Bit := Last.Bits[High(Last.Bits)];
    Size := 1;
    while (Bit.Kind = wkText) and (Size < Length(Bit.Text)) and
      (Ord(Bit.Text[Length(Bit.Text) - Size + 1]) and $C0 = $80) do
      Inc(Size);
    Result := Last.Behind - Size;
  end;
end;

end.
