{ Draws the pages of a whiteboard, for the screen, for pictures and for paper. From render-svg.ts and
  WhiteboardEditor.tsx of apps/whiteboard. Paper and objects have the colors of the original in light
  and dark windows. }
unit Office.Board.Paint;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Math, Office.Json, Office.Slide.Theme, Office.Slide.Shapes, Office.Slide.Text,
  Office.Slide.Canvas, Office.Drawio.Xml, Office.Board.Model, Office.Board.Shapes;

const
  BoardPaper = '#FFFDF8';
  BoardInk = '#1F1D1A';
  StickyFontSize = 16;
  TextFontSize = 20;
  ShapeFontSize = 15;
  { Between the dots and the lines of the grid }
  BoardGrid = 24;

type
  TBoardPictureEvent = function(const Id: string): TBytes of object;

  { How the words of an object are set }
  TBoardWords = record
    Rich: TJson;
    Area: TBoardRect;
    Size: Double;
    Color: TSlideColor;
    Align: string;
    Centered, Bold: Boolean;
  end;

  TBoardPainter = class
  private
    FMetrics: TSlideMetrics;
    FPictures: TStringList;
    FOnPicture: TBoardPictureEvent;
    FHints: Boolean;
    FEditing: string;
    procedure DrawSticky(Canvas: TSlideCanvas; Item: TJson);
    procedure DrawText(Canvas: TSlideCanvas; Item: TJson);
    procedure DrawShape(Canvas: TSlideCanvas; Item: TJson);
    procedure DrawConnector(Canvas: TSlideCanvas; Doc, Item: TJson);
    procedure DrawStroke(Canvas: TSlideCanvas; Item: TJson);
    procedure DrawTable(Canvas: TSlideCanvas; Item: TJson);
    procedure DrawLink(Canvas: TSlideCanvas; Item: TJson);
    procedure DrawImage(Canvas: TSlideCanvas; Item: TJson);
    procedure DrawPlaceholder(Canvas: TSlideCanvas; const Words: TBoardWords; const Text: string);
  public
    { The metrics stay with the caller. }
    constructor Create(AMetrics: TSlideMetrics; AOnPicture: TBoardPictureEvent);
    destructor Destroy; override;
    { After another board was opened }
    procedure ForgetPictures;
    { Nil when there is none }
    function PictureOf(const Id: string): TSlidePicture;
    procedure DrawWords(Canvas: TSlideCanvas; const Words: TBoardWords);
    { How high the words are when they have this width }
    function HeightOfWords(const Words: TBoardWords): Double;
    procedure DrawItem(Canvas: TSlideCanvas; Doc, Item: TJson);
    procedure DrawGround(Canvas: TSlideCanvas; Page: TJson; const Area: TBoardRect);
    { The page, or the objects in Only without the ground. The canvas has the units of the board. }
    procedure DrawPage(Canvas: TSlideCanvas; Doc: TJson; const PageId: string;
      const Area: TBoardRect; Only: TStrings = nil);
    { What is exported of a page as SVG }
    function SvgOf(Doc: TJson; const PageId: string): string;
    { Shows where empty notes and texts are }
    property Hints: Boolean read FHints write FHints;
    { The object whose words are in a field of the window }
    property Editing: string read FEditing write FEditing;
    property Metrics: TSlideMetrics read FMetrics;
  end;

{ NoColor for a color that is none }
function BoardColor(const Text: string; Default: TSlideColor = NoColor): TSlideColor;
{ False for an object that has no words }
function WordsOf(Item: TJson; out Words: TBoardWords): Boolean;
function CellWords(Item: TJson; Row, Column: Integer): TBoardWords;
function CellArea(Item: TJson; Row, Column: Integer): TBoardRect;
function LineHeightOf(Size: Double): Double;
{ The size of the box that a text wants }
function TextBoxSize(const Text: string; Size: Double; HasBox: Boolean): TBoardPoint;
function HasTextBox(Props: TJson): Boolean;
procedure DrawSticker(Canvas: TSlideCanvas; const Id, Tint: string; const Frame: TBoardRect);
function LabelWidth(const Text: string): Double;

implementation

uses
  Office.Epub.Style;

const
  { What is drawn for shadows, as opacity and blur }
  CardShadow = $1C1F1D1A;
  StickyShadow = $261F1D1A;

function BoardColor(const Text: string; Default: TSlideColor): TSlideColor;
begin
  if (Text = '') or not CssColor(Text, Result) then
    Result := Default
  else if Result shr 24 = 0 then
    Result := NoColor;
end;

function LineHeightOf(Size: Double): Double;
begin
  if Size >= 36 then
    Result := 1.18
  else if Size >= 24 then
    Result := 1.28
  else
    Result := 1.46;
end;

function LetterGap(Size: Double): Double;
begin
  if Size >= 36 then
    Result := -0.03 * Size
  else if Size >= 24 then
    Result := -0.022 * Size
  else
    Result := -0.012 * Size;
end;

{ In parts of the size of the letters }
function RoughWidth(const Text: string; Wide, Space, Other: Double): Double;
var
  I: Integer;
  Letters: UnicodeString;
begin
  Result := 0;
  Letters := UTF8Decode(Text);
  for I := 1 to Length(Letters) do
    case Ord(Letters[I]) of
      $1100..$11FF, $3000..$9FFF, $AC00..$D7AF, $FF00..$FFEF: Result := Result + Wide;
      32: Result := Result + Space;
      { The second half of a pair }
      $DC00..$DFFF: ;
    else
      Result := Result + Other;
    end;
end;

function LabelWidth(const Text: string): Double;
begin
  Result := Max(44, Ceil(RoughWidth(Text, 12.5, 7.5, 7.5) + 20));
end;

function HasTextBox(Props: TJson): Boolean;
var
  Ground: string;
begin
  Ground := TextIn(Props, 'background');
  Result := ((Ground <> '') and (Ground <> 'transparent')) or (TextIn(Props, 'borderColor') <> '');
end;

function TextBoxSize(const Text: string; Size: Double; HasBox: Boolean): TBoardPoint;
var
  Lines: TStringList;
  I: Integer;
  Wide, PadX, PadY: Double;
begin
  PadX := 6;
  PadY := 4;
  if HasBox then
  begin
    PadX := 14;
    PadY := 10;
  end;
  Lines := TStringList.Create;
  try
    Lines.Text := Text;
    if (Text = '') or (Text[Length(Text)] = #10) then
      Lines.Add('');
    Wide := 0;
    for I := 0 to Lines.Count - 1 do
      Wide := Max(Wide, RoughWidth(Lines[I], 1.02, 0.34, 0.6));
    Result.X := EnsureRange(Ceil(Wide * Size + PadX * 2 + 12), 96, 960);
    Result.Y := Ceil(Lines.Count * Size * LineHeightOf(Size) + PadY * 2);
  finally
    Lines.Free;
  end;
end;

function AreaOf(X, Y, W, H: Double): TBoardRect;
begin
  Result := BoardRect(X, Y, Max(10, W), Max(10, H));
end;

function WordsOf(Item: TJson; out Words: TBoardWords): Boolean;
var
  Kind: string;
  Props: TJson;
  Frame, Inner: TBoardRect;
begin
  Words := Default(TBoardWords);
  Kind := TextIn(Item, 'kind');
  Props := Item.Find('props');
  Frame := FrameOf(Item);
  Words.Rich := Member(Props, 'text');
  Words.Color := BoardColor(BoardInk);
  Result := True;
  if Kind = 'sticky' then
  begin
    Words.Area := AreaOf(Frame.X + 20, Frame.Y + 18, Frame.W - 40, Frame.H - 36);
    Words.Size := NumberOf(Props, 'fontSize', StickyFontSize);
    Words.Align := TextIn(Props, 'align', 'center');
    Words.Centered := True;
  end
  else if Kind = 'text' then
  begin
    if HasTextBox(Props) then
      Words.Area := AreaOf(Frame.X + 14, Frame.Y + 10, Frame.W - 28, Frame.H - 20)
    else
      Words.Area := AreaOf(Frame.X + 6, Frame.Y + 4, Frame.W - 12, Frame.H - 8);
    Words.Size := NumberOf(Props, 'fontSize', TextFontSize);
    Words.Align := TextIn(Props, 'align', 'left');
    Words.Color := BoardColor(TextIn(Props, 'color'), Words.Color);
  end
  else if Kind = 'shape' then
  begin
    Inner := ShapeTextArea(TextIn(Props, 'shape'), Frame.W, Frame.H);
    Words.Area := AreaOf(Frame.X + Inner.X, Frame.Y + Inner.Y, Inner.W, Inner.H);
    Words.Size := NumberOf(Props, 'fontSize', ShapeFontSize);
    Words.Align := TextIn(Props, 'align', 'center');
    Words.Centered := True;
  end
  else
    Result := False;
  if Words.Size <= 0 then
    Words.Size := TextFontSize;
end;

function CellArea(Item: TJson; Row, Column: Integer): TBoardRect;
var
  Props: TJson;
  Frame: TBoardRect;
begin
  Frame := FrameOf(Item);
  Props := Item.Find('props');
  Result.W := Frame.W / Props.Find('colIds').Count;
  Result.H := Frame.H / Props.Find('rowIds').Count;
  Result.X := Frame.X + Column * Result.W;
  Result.Y := Frame.Y + Row * Result.H;
end;

function CellWords(Item: TJson; Row, Column: Integer): TBoardWords;
var
  Props: TJson;
  Area: TBoardRect;
begin
  Props := Item.Find('props');
  Area := CellArea(Item, Row, Column);
  Result := Default(TBoardWords);
  Result.Rich := Member(Props.Find('cells'), CellKey(Props, Row, Column));
  Result.Area := AreaOf(Area.X + 12, Area.Y + 4, Area.W - 24, Area.H - 8);
  Result.Size := NumberOf(Props, 'fontSize', 14);
  Result.Color := BoardColor(BoardInk);
  Result.Align := 'left';
  Result.Centered := True;
  Result.Bold := (Row = 0) and FlagIn(Props, 'headerRow');
end;

{ Words in lines }

type
  TWordPiece = record
    Text: string;
    Style: TLetterStyle;
    Color: TSlideColor;
    Underline, Strike, IsSpace: Boolean;
    X, Width: Double;
    Line: Integer;
  end;
  TWordPieces = array of TWordPiece;
  TWordLine = record
    Width: Double;
    Align: string;
  end;
  TWordLines = array of TWordLine;

{ Lines end between words, and inside of a word only when it is wider than the room. }
procedure SetWords(Metrics: TSlideMetrics; const Words: TBoardWords; out Pieces: TWordPieces;
  out Lines: TWordLines);
var
  Gap, X: Double;
  Count: Integer;

  function Measured(const Text: string; const Style: TLetterStyle): Double;
  begin
    Result := Metrics.Measure(Text, Style) + Gap * Length(UTF8Decode(Text));
  end;

  procedure NewLine(const Align: string);
  begin
    SetLength(Lines, Length(Lines) + 1);
    Lines[High(Lines)].Align := Align;
    Lines[High(Lines)].Width := 0;
    X := 0;
  end;

  procedure Put(const Piece: TWordPiece);
  begin
    if Count = Length(Pieces) then
      SetLength(Pieces, Count * 2 + 16);
    Pieces[Count] := Piece;
    Pieces[Count].X := X;
    Pieces[Count].Line := High(Lines);
    X := X + Piece.Width;
    if not Piece.IsSpace then
      Lines[High(Lines)].Width := X;
    Inc(Count);
  end;

  procedure PutInParts(const Piece: TWordPiece; const Align: string);
  var
    Part: TWordPiece;
    Rest, Letter: string;
    W: Double;
  begin
    Part := Piece;
    Part.Text := '';
    Part.Width := 0;
    Rest := Piece.Text;
    while Rest <> '' do
    begin
      Letter := Copy(Rest, 1, Max(ClusterLength(Rest, 1), 1));
      Delete(Rest, 1, Length(Letter));
      W := Measured(Letter, Piece.Style);
      if (X + Part.Width + W > Words.Area.W) and (X + Part.Width > 0) then
      begin
        if Part.Text <> '' then
          Put(Part);
        NewLine(Align);
        Part.Text := '';
        Part.Width := 0;
      end;
      Part.Text := Part.Text + Letter;
      Part.Width := Part.Width + W;
    end;
    if Part.Text <> '' then
      Put(Part);
  end;

var
  P, R, I, From: Integer;
  Paragraphs, Runs, Run: TJson;
  Align, Text: string;
  Piece: TWordPiece;
  Word_: TWordPieces;
  Width: Double;

  procedure FlushWord;
  var
    J: Integer;
  begin
    if Word_ = nil then
      Exit;
    if (X > 0) and (X + Width > Words.Area.W + 0.01) then
      NewLine(Align);
    for J := 0 to High(Word_) do
      if Width > Words.Area.W + 0.01 then
        PutInParts(Word_[J], Align)
      else
        Put(Word_[J]);
    Word_ := nil;
    Width := 0;
  end;

begin
  Pieces := nil;
  Lines := nil;
  Count := 0;
  X := 0;
  Gap := LetterGap(Words.Size);
  Paragraphs := Member(Words.Rich, 'paragraphs');
  if not IsList(Paragraphs) then
    Exit;
  for P := 0 to Paragraphs.Count - 1 do
  begin
    Align := TextIn(Paragraphs[P], 'align', Words.Align);
    NewLine(Align);
    Word_ := nil;
    Width := 0;
    Runs := Member(Paragraphs[P], 'runs');
    if IsList(Runs) then
      for R := 0 to Runs.Count - 1 do
      begin
        Run := Runs[R];
        Text := TextIn(Run, 'text');
        Piece := Default(TWordPiece);
        Piece.Style.Size := Words.Size;
        Piece.Style.Bold := Words.Bold or FlagIn(Run, 'bold');
        Piece.Style.Italic := FlagIn(Run, 'italic');
        Piece.Underline := FlagIn(Run, 'underline');
        Piece.Strike := FlagIn(Run, 'strike');
        Piece.Color := BoardColor(TextIn(Run, 'color'), Words.Color);
        I := 1;
        while I <= Length(Text) do
        begin
          From := I;
          Piece.IsSpace := Text[I] in [' ', #9];
          while (I <= Length(Text)) and ((Text[I] in [' ', #9]) = Piece.IsSpace) do
            Inc(I);
          Piece.Text := Copy(Text, From, I - From);
          Piece.Style.Font := '';
          Piece.Style := DrawnStyle(Piece.Style, Piece.Text);
          Piece.Width := Measured(Piece.Text, Piece.Style);
          if Piece.IsSpace then
          begin
            FlushWord;
            Put(Piece);
          end
          else
          begin
            Word_ := Concat(Word_, [Piece]);
            Width := Width + Piece.Width;
          end;
        end;
      end;
    FlushWord;
  end;
  SetLength(Pieces, Count);
end;

function TBoardPainter.HeightOfWords(const Words: TBoardWords): Double;
var
  Pieces: TWordPieces;
  Lines: TWordLines;
begin
  SetWords(FMetrics, Words, Pieces, Lines);
  Result := Length(Lines) * Words.Size * LineHeightOf(Words.Size);
end;

procedure TBoardPainter.DrawWords(Canvas: TSlideCanvas; const Words: TBoardWords);
var
  Pieces: TWordPieces;
  Lines: TWordLines;
  I: Integer;
  Step, Top, Ascent, Descent, Left: Double;
  Letters: TSlideLetters;
  Room: TSlidePath;
  TooMuch: Boolean;
begin
  SetWords(FMetrics, Words, Pieces, Lines);
  if Pieces = nil then
    Exit;
  Step := Words.Size * LineHeightOf(Words.Size);
  Top := Words.Area.Y;
  TooMuch := Length(Lines) * Step > Words.Area.H + 1;
  if Words.Centered and not TooMuch then
    Top := Top + (Words.Area.H - Length(Lines) * Step) / 2;
  if TooMuch then
  begin
    Canvas.Save;
    Room.Clear;
    Room.Rect(Words.Area.X - 2, Words.Area.Y, Words.Area.W + 4, Words.Area.H);
    Canvas.Clip(Room);
  end;
  for I := 0 to High(Pieces) do
  begin
    if Pieces[I].IsSpace and not Pieces[I].Underline and not Pieces[I].Strike then
      Continue;
    Left := Words.Area.X + Pieces[I].X;
    if Lines[Pieces[I].Line].Align = 'center' then
      Left := Left + (Words.Area.W - Lines[Pieces[I].Line].Width) / 2
    else if Lines[Pieces[I].Line].Align = 'right' then
      Left := Left + Words.Area.W - Lines[Pieces[I].Line].Width;
    FMetrics.Heights(Pieces[I].Style, Ascent, Descent);
    Letters := Default(TSlideLetters);
    Letters.Text := Pieces[I].Text;
    Letters.Style := Pieces[I].Style;
    Letters.Color := Pieces[I].Color;
    Letters.X := Left;
    Letters.Baseline := Top + Pieces[I].Line * Step + (Step - Ascent - Descent) / 2 + Ascent;
    Letters.Width := Pieces[I].Width;
    Letters.Spacing := LetterGap(Words.Size);
    Letters.Underline := Pieces[I].Underline;
    Letters.Strike := Pieces[I].Strike;
    Canvas.DrawLetters(Letters);
  end;
  if TooMuch then
    Canvas.Restore;
end;

{ TBoardPainter }

constructor TBoardPainter.Create(AMetrics: TSlideMetrics; AOnPicture: TBoardPictureEvent);
begin
  inherited Create;
  FMetrics := AMetrics;
  FOnPicture := AOnPicture;
  FPictures := TStringList.Create;
  FPictures.CaseSensitive := True;
  FPictures.OwnsObjects := True;
end;

destructor TBoardPainter.Destroy;
begin
  FPictures.Free;
  inherited;
end;

procedure TBoardPainter.ForgetPictures;
begin
  FPictures.Clear;
end;

function TBoardPainter.PictureOf(const Id: string): TSlidePicture;
var
  At: Integer;
  Data: TBytes;
  Header: TImageHeader;
begin
  At := FPictures.IndexOf(Id);
  if At >= 0 then
    Exit(TSlidePicture(FPictures.Objects[At]));
  Result := nil;
  Data := nil;
  if (Id <> '') and Assigned(FOnPicture) then
    Data := FOnPicture(Id);
  if Data = nil then
    Exit;
  Result := TSlidePicture.Create(Data);
  if ReadImageHeader(Data, Header) and (Result.Width = 0) then
  begin
    Result.Width := Header.Width;
    Result.Height := Header.Height;
  end;
  FPictures.AddObject(Id, Result);
end;

function BoxPath(const Frame: TBoardRect; Radius: Double = 0): TSlidePath;
begin
  Result.Clear;
  if Radius > 0 then
    Result.RoundRect(Frame.X, Frame.Y, Frame.W, Frame.H, Radius)
  else
    Result.Rect(Frame.X, Frame.Y, Frame.W, Frame.H);
end;

function LinePen(Color: TSlideColor; Width: Double; const Style: string = ''): TSlidePen;
begin
  Result := Default(TSlidePen);
  Result.Color := Color;
  Result.Width := Width;
  Result.Cap := 'round';
  Result.Join := 'round';
  Result.Dash := LineDashes(Style, Width);
end;

function LinePath(X1, Y1, X2, Y2: Double): TSlidePath;
begin
  Result.Clear;
  Result.M(X1, Y1);
  Result.L(X2, Y2);
end;

{ The whole picture in the frame, or as much of it as fills the frame }
procedure FitPicture(Canvas: TSlideCanvas; Picture: TSlidePicture; const Frame: TBoardRect;
  Fill: Boolean = False);
var
  Factor, W, H: Double;
  Cut: TSlideRect;
begin
  if (Picture.Width <= 0) or (Picture.Height <= 0) then
    Exit;
  if Fill then
  begin
    Factor := Max(Frame.W / Picture.Width, Frame.H / Picture.Height);
    Cut := NoCut;
    Cut.Left := (1 - Frame.W / (Picture.Width * Factor)) / 2;
    Cut.Right := Cut.Left;
    Cut.Top := (1 - Frame.H / (Picture.Height * Factor)) / 2;
    Cut.Bottom := Cut.Top;
    Canvas.DrawPicture(Picture, Cut, Frame.X, Frame.Y, Frame.W, Frame.H, 1);
    Exit;
  end;
  Factor := Min(Frame.W / Picture.Width, Frame.H / Picture.Height);
  W := Picture.Width * Factor;
  H := Picture.Height * Factor;
  Canvas.DrawPicture(Picture, NoCut, Frame.X + (Frame.W - W) / 2, Frame.Y + (Frame.H - H) / 2, W,
    H, 1);
end;

procedure TBoardPainter.DrawPlaceholder(Canvas: TSlideCanvas; const Words: TBoardWords;
  const Text: string);
var
  Hint: TBoardWords;
begin
  Hint := Words;
  Hint.Rich := PlainToRich(Text);
  Hint.Color := WithOpacity(BoardColor(BoardInk), 0.34);
  try
    DrawWords(Canvas, Hint);
  finally
    Hint.Rich.Free;
  end;
end;

procedure TBoardPainter.DrawSticky(Canvas: TSlideCanvas; Item: TJson);
var
  Frame: TBoardRect;
  Sheen: TSlideInk;
  Words: TBoardWords;
begin
  Frame := FrameOf(Item);
  Canvas.SetShadow(WithOpacity(BoardColor(BoardInk), 0.16), 0, 1, 7);
  Canvas.FillPath(LiftShadow(BoardRect(Frame.X, Frame.Y, Frame.W, Frame.H - 4)),
    SolidInk(BoardColor(TextIn(Item.Find('props'), 'color'), $FFFFF3A1)));
  Canvas.SetShadow(StickyShadow, 0, 5, 12);
  Canvas.FillPath(BoxPath(Frame, 4), SolidInk(BoardColor(TextIn(Item.Find('props'), 'color'),
    $FFFFF3A1)));
  Canvas.SetShadow(NoColor, 0, 0, 0);
  Canvas.StrokePath(BoxPath(Frame, 4), LinePen(WithOpacity(BoardColor(BoardInk), 0.09), 1));
  Sheen := Default(TSlideInk);
  Sheen.Kind := inkLinear;
  SetLength(Sheen.Stops, 2);
  Sheen.Stops[0].Pos := 0;
  Sheen.Stops[0].Color := $3DFFFFFF;
  Sheen.Stops[1].Pos := 1;
  Sheen.Stops[1].Color := $01FFFFFF;
  Sheen.X1 := Frame.X;
  Sheen.Y1 := Frame.Y;
  Sheen.X2 := Frame.X;
  Sheen.Y2 := Frame.Y + Frame.H * 0.22;
  Canvas.FillPath(BoxPath(BoardRect(Frame.X, Frame.Y, Frame.W, Frame.H * 0.22)), Sheen);
  if TextIn(Item, 'id') = FEditing then
    Exit;
  WordsOf(Item, Words);
  if FHints and (Trim(RichToPlain(Words.Rich)) = '') then
    DrawPlaceholder(Canvas, Words, '메모')
  else
    DrawWords(Canvas, Words);
end;

procedure TBoardPainter.DrawText(Canvas: TSlideCanvas; Item: TJson);
var
  Frame: TBoardRect;
  Props: TJson;
  Words: TBoardWords;
  IsEmpty: Boolean;
  Pen: TSlidePen;
begin
  Frame := FrameOf(Item);
  Props := Item.Find('props');
  WordsOf(Item, Words);
  IsEmpty := Trim(RichToPlain(Words.Rich)) = '';
  if HasTextBox(Props) then
  begin
    Canvas.FillPath(BoxPath(Frame, 8), SolidInk(BoardColor(TextIn(Props, 'background'))));
    Canvas.StrokePath(BoxPath(Frame, 8), LinePen(BoardColor(TextIn(Props, 'borderColor')), 1));
  end
  else if FHints and IsEmpty and (TextIn(Item, 'id') <> FEditing) then
  begin
    Pen := LinePen($FFBEB7AA, 1);
    Pen.Dash := [4, 4];
    Canvas.StrokePath(BoxPath(Frame, 4), Pen);
  end;
  if TextIn(Item, 'id') = FEditing then
    Exit;
  if FHints and IsEmpty then
    DrawPlaceholder(Canvas, Words, '텍스트')
  else
    DrawWords(Canvas, Words);
end;

procedure TBoardPainter.DrawShape(Canvas: TSlideCanvas; Item: TJson);
var
  Frame: TBoardRect;
  Props: TJson;
  Words: TBoardWords;
  Fill: TSlideColor;
  Width: Double;
  Path: TSlidePath;
begin
  Frame := FrameOf(Item);
  Props := Item.Find('props');
  Width := NumberOf(Props, 'strokeWidth', 1.75);
  Path := ShapeOutline(TextIn(Props, 'shape'), Frame.W, Frame.H, Width / 2);
  Path.Transform(1, 1, Frame.X, Frame.Y);
  Fill := BoardColor(TextIn(Props, 'fill'));
  if Fill <> NoColor then
  begin
    Canvas.SetShadow(CardShadow, 0, 3, 10);
    Canvas.FillPath(Path, SolidInk(Fill));
    Canvas.SetShadow(NoColor, 0, 0, 0);
  end;
  if Width > 0 then
    Canvas.StrokePath(Path, LinePen(BoardColor(TextIn(Props, 'stroke')), Width,
      TextIn(Props, 'lineStyle')));
  if (TextIn(Item, 'id') <> FEditing) and WordsOf(Item, Words) then
    DrawWords(Canvas, Words);
end;

procedure TBoardPainter.DrawConnector(Canvas: TSlideCanvas; Doc, Item: TJson);
var
  Props: TJson;
  Look: TConnectorLook;
  Color: TSlideColor;
  Width: Double;
  Text: string;
  Words: TBoardWords;
  Pill: TBoardRect;

  procedure Head(const Shape: TConnectorHead);
  var
    Ring: TSlidePath;
  begin
    case Shape.Kind of
      hkChevron: Canvas.StrokePath(Shape.Path, LinePen(Color, Width));
      hkStealth: Canvas.FillPath(Shape.Path, SolidInk(Color));
      hkRing:
        begin
          Ring.Clear;
          Ring.Ellipse(Shape.Center.X, Shape.Center.Y, Shape.Radius, Shape.Radius);
          Canvas.FillPath(Ring, SolidInk(BoardColor(BoardPaper)));
          Canvas.StrokePath(Ring, LinePen(Color, Max(1.75, Width)));
        end;
    end;
  end;

begin
  Props := Item.Find('props');
  Look := ConnectorLookOf(Doc, Item);
  Width := NumberOf(Props, 'strokeWidth', 2);
  Color := BoardColor(TextIn(Props, 'color'), $FF475569);
  Canvas.StrokePath(Look.Shaft, LinePen(Color, Width, TextIn(Props, 'lineStyle')));
  Head(Look.StartHead);
  Head(Look.EndHead);
  Text := Trim(RichToPlain(Props.Find('label')));
  if (Text = '') or (TextIn(Item, 'id') = FEditing) then
    Exit;
  Pill.W := LabelWidth(Text);
  Pill.H := 24;
  Pill.X := Look.Middle.X - Pill.W / 2;
  Pill.Y := Look.Middle.Y - 12;
  Canvas.SetShadow(CardShadow, 0, 3, 10);
  Canvas.FillPath(BoxPath(Pill, 12), SolidInk($FFFFFFFF));
  Canvas.SetShadow(NoColor, 0, 0, 0);
  Canvas.StrokePath(BoxPath(Pill, 12), LinePen($FFE4DFD5, 1));
  Words := Default(TBoardWords);
  Words.Rich := PlainToRich(Text);
  try
    { It is never broken into lines. }
    Words.Area := BoardRect(Pill.X - 100, Pill.Y, Pill.W + 200, Pill.H);
    Words.Size := 12.5;
    Words.Color := BoardColor(BoardInk);
    Words.Align := 'center';
    Words.Centered := True;
    DrawWords(Canvas, Words);
  finally
    Words.Rich.Free;
  end;
end;

procedure TBoardPainter.DrawStroke(Canvas: TSlideCanvas; Item: TJson);
var
  Props: TJson;
  Path: TSlidePath;
  IsMarker: Boolean;
  Opacity: Double;
begin
  Props := Item.Find('props');
  IsMarker := TextIn(Props, 'tool') = 'highlighter';
  Opacity := 1;
  if IsMarker then
    Opacity := 0.35;
  Path := StrokeOutline(StrokePoints(Props), NumberOf(Props, 'width', 4), IsMarker);
  Path.Transform(1, 1, NumberOf(Item, 'x'), NumberOf(Item, 'y'));
  Canvas.FillPath(Path, SolidInk(WithOpacity(BoardColor(TextIn(Props, 'color'),
    BoardColor(BoardInk)), NumberOf(Props, 'opacity', Opacity))));
end;

procedure TBoardPainter.DrawImage(Canvas: TSlideCanvas; Item: TJson);
var
  Picture: TSlidePicture;
  Frame: TBoardRect;
  Pen: TSlidePen;
begin
  Frame := FrameOf(Item);
  Picture := PictureOf(TextIn(Item.Find('props'), 'resourceId'));
  if Picture <> nil then
    FitPicture(Canvas, Picture, Frame)
  else if FHints then
  begin
    Canvas.FillPath(BoxPath(Frame, 8), SolidInk($FFF7F5F0));
    Pen := LinePen($FFBEB7AA, 1);
    Pen.Dash := [4, 4];
    Canvas.StrokePath(BoxPath(Frame, 8), Pen);
  end;
end;

procedure TBoardPainter.DrawTable(Canvas: TSlideCanvas; Item: TJson);
var
  Props: TJson;
  Frame, Cell: TBoardRect;
  Rows, Columns, R, C: Integer;
  Pen: TSlidePen;
begin
  Props := Item.Find('props');
  Frame := FrameOf(Item);
  Rows := Props.Find('rowIds').Count;
  Columns := Props.Find('colIds').Count;
  Canvas.SetShadow(CardShadow, 0, 3, 10);
  Canvas.FillPath(BoxPath(Frame, 10), SolidInk($FFFFFFFF));
  Canvas.SetShadow(NoColor, 0, 0, 0);
  Canvas.Save;
  Canvas.Clip(BoxPath(Frame, 10));
  if FlagIn(Props, 'headerRow') then
    Canvas.FillPath(BoxPath(BoardRect(Frame.X, Frame.Y, Frame.W, Frame.H / Rows)),
      SolidInk($FFF7F5F0));
  Pen := LinePen($FFE4DFD5, 1);
  Cell := CellArea(Item, 0, 0);
  for R := 1 to Rows - 1 do
    Canvas.StrokePath(LinePath(Frame.X, Frame.Y + R * Cell.H, Frame.Right, Frame.Y + R * Cell.H),
      Pen);
  for C := 1 to Columns - 1 do
    Canvas.StrokePath(LinePath(Frame.X + C * Cell.W, Frame.Y, Frame.X + C * Cell.W, Frame.Bottom),
      Pen);
  for R := 0 to Rows - 1 do
    for C := 0 to Columns - 1 do
      if FEditing <> TextIn(Item, 'id') + '|' + IntToStr(R) + '|' + IntToStr(C) then
        DrawWords(Canvas, CellWords(Item, R, C));
  Canvas.Restore;
  Canvas.StrokePath(BoxPath(Frame, 10), LinePen($FFD4CEC3, 1.2));
end;

{ Letters in one line that end with three dots when there is no room }
procedure DrawLine(Canvas: TSlideCanvas; Metrics: TSlideMetrics; const Text: string; X, Baseline,
  Width, Size: Double; Bold: Boolean; Color: TSlideColor);
var
  Letters: TSlideLetters;
  Rest: UnicodeString;
begin
  Letters := Default(TSlideLetters);
  Letters.Text := Text;
  Letters.Style.Size := Size;
  Letters.Style.Bold := Bold;
  Letters.Style := DrawnStyle(Letters.Style, Text);
  Letters.Width := Metrics.Measure(Text, Letters.Style);
  Rest := UTF8Decode(Text);
  while (Letters.Width > Width) and (Length(Rest) > 1) do
  begin
    SetLength(Rest, Max(1, Min(Length(Rest) - 1, Trunc(Length(Rest) * Width / Letters.Width))));
    Letters.Text := UTF8Encode(Rest) + '…';
    Letters.Width := Metrics.Measure(Letters.Text, Letters.Style);
  end;
  Letters.X := X;
  Letters.Baseline := Baseline;
  Letters.Color := Color;
  Canvas.DrawLetters(Letters);
end;

procedure TBoardPainter.DrawLink(Canvas: TSlideCanvas; Item: TJson);
var
  Props: TJson;
  Frame: TBoardRect;
  Picture: TSlidePicture;
  X, W: Double;
begin
  Props := Item.Find('props');
  Frame := FrameOf(Item);
  Canvas.SetShadow(CardShadow, 0, 3, 10);
  Canvas.FillPath(BoxPath(Frame, 12), SolidInk($FFFFFFFF));
  Canvas.SetShadow(NoColor, 0, 0, 0);
  Canvas.StrokePath(BoxPath(Frame, 12), LinePen($FFE4DFD5, 1.2));
  X := Frame.X + 18;
  W := Max(Frame.W - 36, 10);
  Picture := PictureOf(TextIn(Props, 'previewResourceId'));
  if Picture <> nil then
  begin
    FitPicture(Canvas, Picture, BoardRect(Frame.X + 10, Frame.Y + 10, 92, Max(40, Frame.H - 20)),
      True);
    X := Frame.X + 112;
    W := Max(Frame.W - 126, 10);
  end;
  DrawLine(Canvas, FMetrics, TextIn(Props, 'title', TextIn(Props, 'url')) + ' ↗', X, Frame.Y + 34,
    W, 14.5, True, BoardColor(BoardInk));
  if TextIn(Props, 'description') <> '' then
    DrawLine(Canvas, FMetrics, TextIn(Props, 'description'), X, Frame.Y + 56, W, 12, False,
      $FF6E685F);
  DrawLine(Canvas, FMetrics, TextIn(Props, 'url'), X, Frame.Bottom - 16, W, 11.5, False,
    $FFC45234);
end;

procedure DrawSvgNode(Canvas: TSlideCanvas; Node: TXmlNode);
var
  I: Integer;
  Path: TSlidePath;
  Frame: TBoardRect;
  Letters: TSlideLetters;

  function Value(const Name: string): Double;
  var
    Code: Integer;
  begin
    Val(Node.Attribute(Name, '0'), Result, Code);
  end;

begin
  if Node.Kind <> xnElement then
    Exit;
  if (Node.Name = 'svg') or (Node.Name = 'g') then
  begin
    { This one only repeats what comes after it. }
    if Node.Has('fill') then
      Exit;
    Canvas.Save;
    if Node.Has('transform') then
    begin
      Canvas.Move(50, 50);
      Canvas.Turn(-45);
      Canvas.Move(-50, -50);
    end;
    for I := 0 to High(Node.Items) do
      DrawSvgNode(Canvas, Node.Items[I]);
    Canvas.Restore;
    Exit;
  end;
  if Node.Name = 'text' then
  begin
    Letters := Default(TSlideLetters);
    Letters.Text := Node.Text;
    Letters.Style.Size := Value('font-size');
    Letters.Style.Bold := True;
    Letters.Style := DrawnStyle(Letters.Style, Letters.Text);
    { A digit is a little wider than half of its height. }
    Letters.Width := Letters.Style.Size * 0.556;
    Letters.X := Value('x') - Letters.Width / 2;
    Letters.Baseline := Value('y');
    Letters.Color := BoardColor(Node.Attribute('fill'));
    Canvas.DrawLetters(Letters);
    Exit;
  end;
  Path.Clear;
  if Node.Name = 'path' then
    Path := SvgToPath(Node.Attribute('d'))
  else if Node.Name = 'circle' then
    Path.Ellipse(Value('cx'), Value('cy'), Value('r'), Value('r'))
  else if Node.Name = 'rect' then
  begin
    Frame := BoardRect(Value('x'), Value('y'), Value('width'), Value('height'));
    Path := BoxPath(Frame, Value('rx'));
  end;
  Canvas.FillPath(Path, SolidInk(BoardColor(Node.Attribute('fill'))));
  if Node.Has('stroke') then
    Canvas.StrokePath(Path, LinePen(BoardColor(Node.Attribute('stroke')), Value('stroke-width')));
end;

procedure DrawSticker(Canvas: TSlideCanvas; const Id, Tint: string; const Frame: TBoardRect);
var
  Pool: TXmlPool;
  Factor: Double;
begin
  Pool := TXmlPool.Create;
  Canvas.Save;
  try
    Factor := Min(Frame.W, Frame.H) / 100;
    Canvas.Move(Frame.X + (Frame.W - 100 * Factor) / 2, Frame.Y + (Frame.H - 100 * Factor) / 2);
    Canvas.Stretch(Factor, Factor);
    DrawSvgNode(Canvas, Pool.Parse('<svg>' + StickerSvg(Id, Tint) + '</svg>'));
  finally
    Canvas.Restore;
    Pool.Free;
  end;
end;

procedure TBoardPainter.DrawItem(Canvas: TSlideCanvas; Doc, Item: TJson);
var
  Kind: string;
  Angle: Double;
  Center: TBoardPoint;
begin
  Kind := TextIn(Item, 'kind');
  if Kind = 'connector' then
  begin
    DrawConnector(Canvas, Doc, Item);
    Exit;
  end;
  Angle := NumberOf(Item, 'rotation');
  if Abs(Angle) > 1e-4 then
  begin
    Center := FrameOf(Item).Center;
    Canvas.Save;
    Canvas.Move(Center.X, Center.Y);
    Canvas.Turn(Angle);
    Canvas.Move(-Center.X, -Center.Y);
  end;
  if Kind = 'sticky' then
    DrawSticky(Canvas, Item)
  else if Kind = 'text' then
    DrawText(Canvas, Item)
  else if Kind = 'shape' then
    DrawShape(Canvas, Item)
  else if Kind = 'stroke' then
    DrawStroke(Canvas, Item)
  else if Kind = 'image' then
    DrawImage(Canvas, Item)
  else if Kind = 'table' then
    DrawTable(Canvas, Item)
  else if Kind = 'sticker' then
    DrawSticker(Canvas, TextIn(Item.Find('props'), 'stickerId'),
      TextIn(Item.Find('props'), 'tint'), FrameOf(Item))
  else if Kind = 'link' then
    DrawLink(Canvas, Item);
  if Abs(Angle) > 1e-4 then
    Canvas.Restore;
end;

procedure TBoardPainter.DrawGround(Canvas: TSlideCanvas; Page: TJson; const Area: TBoardRect);
var
  Ground: TJson;
  Kind: string;
  Color: TSlideColor;
  Path: TSlidePath;
  X, Y, X0, Y0: Double;
  Dots: Boolean;
  Picture: TSlidePicture;
begin
  Ground := Page.Find('background');
  Kind := TextIn(Ground, 'kind');
  Color := BoardColor(TextIn(Ground, 'color'), BoardColor(BoardPaper));
  if (Kind = 'image') or SameText(TextIn(Ground, 'color'), '#FFFFFF') and FHints then
    Color := BoardColor(BoardPaper);
  Canvas.FillPath(BoxPath(Area), SolidInk(Color));
  if Kind = 'image' then
  begin
    Picture := PictureOf(TextIn(Ground, 'resourceId'));
    if Picture <> nil then
      FitPicture(Canvas, Picture, BoardRect(0, 0, NumberOf(Ground, 'width'),
        NumberOf(Ground, 'height')));
    Exit;
  end;
  { A free page shows its dots in the window until they are put away. }
  Dots := TextIn(Ground, 'pattern') = 'dot';
  if (Kind = 'solid') and FHints and (TextIn(Page, 'format') = 'freeform') and
    not FlagIn(Page, 'gridHidden') then
    Dots := True
  else if Kind <> 'grid' then
    Exit;
  X0 := Floor(Area.X / BoardGrid) * BoardGrid;
  Y0 := Floor(Area.Y / BoardGrid) * BoardGrid;
  { So far away that the grid would only be a gray }
  if (Area.W / BoardGrid) * (Area.H / BoardGrid) > 60000 then
    Exit;
  Path.Clear;
  if Dots then
  begin
    Y := Y0 + 12;
    while Y < Area.Bottom + 2 do
    begin
      X := X0 + 12;
      while X < Area.Right + 2 do
      begin
        Path.Ellipse(X, Y, 1.05, 1.05);
        X := X + BoardGrid;
      end;
      Y := Y + BoardGrid;
    end;
    Canvas.FillPath(Path, SolidInk(WithOpacity(BoardColor(BoardInk), 0.14)));
    Exit;
  end;
  X := X0;
  while X < Area.Right do
  begin
    if X >= Area.X then
    begin
      Path.M(X, Area.Y);
      Path.L(X, Area.Bottom);
    end;
    X := X + BoardGrid;
  end;
  Y := Y0;
  while Y < Area.Bottom do
  begin
    if Y >= Area.Y then
    begin
      Path.M(Area.X, Y);
      Path.L(Area.Right, Y);
    end;
    Y := Y + BoardGrid;
  end;
  Canvas.StrokePath(Path, LinePen($FFE4DFD5, 1));
end;

procedure TBoardPainter.DrawPage(Canvas: TSlideCanvas; Doc: TJson; const PageId: string;
  const Area: TBoardRect; Only: TStrings);
var
  Page: TJson;
  List: TList;
  I: Integer;
  Frame: TBoardRect;
begin
  Page := FindPage(Doc, PageId);
  if Page = nil then
    Exit;
  if Only = nil then
    DrawGround(Canvas, Page, Area);
  List := PageObjects(Doc, PageId);
  try
    for I := 0 to List.Count - 1 do
    begin
      if (Only <> nil) and (Only.IndexOf(TextIn(TJson(List[I]), 'id')) < 0) then
        Continue;
      { Room for shadows, and for connectors that swing out }
      Frame := ExtentOf(Doc, TJson(List[I]));
      if TextIn(TJson(List[I]), 'kind') = 'connector' then
        Frame := BoardRect(Frame.X - 170, Frame.Y - 170, Frame.W + 340, Frame.H + 340)
      else
        Frame := BoardRect(Frame.X - 24, Frame.Y - 24, Frame.W + 48, Frame.H + 48);
      if Frame.Meets(Area) then
        DrawItem(Canvas, Doc, TJson(List[I]));
    end;
  finally
    List.Free;
  end;
end;

function TBoardPainter.SvgOf(Doc: TJson; const PageId: string): string;
var
  Canvas: TSvgSlideCanvas;
  Area: TBoardRect;
begin
  Area := PageBounds(Doc, PageId);
  Canvas := TSvgSlideCanvas.Create(Max(1, Round(Area.W)), Max(1, Round(Area.H)));
  try
    Canvas.Move(-Area.X, -Area.Y);
    DrawPage(Canvas, Doc, PageId, Area);
    Result := Canvas.Content;
  finally
    Canvas.Free;
  end;
end;

end.
