{ Where the text of a Markdown document stands on its page: words in lines, and what is drawn
  behind them. The measures are those of apps/markdown/src/renderer/styles.css. }
unit Office.Markdown.Layout;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, Math, StrUtils, SysUtils, Vcl.Graphics, Vcl.VectorGraphics, Office.Ui,
  Office.Markdown.Types, Office.Markdown.Inline;

type
  TMdPieceKind = (pkText, pkPicture, pkBreak,
    { A thing with a word in a frame: a formula, or a picture that is not here }
    pkChip);

  { Letters that look the same, one behind the other, or a thing }
  TMdPiece = record
    Kind: TMdPieceKind;
    { The bytes of the text of its block. A text that is still being put together has none. }
    First, Size: Integer;
    X, Width, Height, Baseline: Double;
    FontSize: Double;
    Bold, Italic, Mono, Strike, Underline: Boolean;
    Color, Ground: TColor;
    Text, Link: string;
    Picture: TPicture;
    IsTyping: Boolean;
  end;

  TMdLine = record
    { nil for signs that are not in the text, such as the number of an item }
    Leaf: TMdNode;
    { Bytes of the text. Behind is where the next line begins. }
    First, Behind: Integer;
    { The text goes on in the next line. }
    GoesOn: Boolean;
    X, Room, Top, Height: Double;
    Pieces: array of TMdPiece;
  end;

  TMdShapeKind = (skBox, skDisc, skCheck);

  TMdShape = record
    Kind: TMdShapeKind;
    X, Y, Width, Height, Radius: Double;
    Fill, Border: TColor;
    LineWidth: Double;
    { Of a check box }
    Leaf: TMdNode;
    IsChecked: Boolean;
  end;

  { One block at the top of the document, with everything in it. Y is 0 at its top. }
  TMdBox = class
  public
    Stamp: Int64;
    { The block above is a note too, so that there is no line between them. }
    FollowsNote: Boolean;
    MarginTop, MarginBottom, Height: Double;
    { Set by who puts the boxes below each other }
    Top: Double;
    Lines: array of TMdLine;
    LineCount: Integer;
    Shapes: array of TMdShape;
    ShapeCount: Integer;
  end;

  TMdPictureEvent = function(const Source: string): TPicture of object;

  { A text that is still being put together, at a place in a block }
  TMdTyping = record
    Leaf: TMdNode;
    Offset: Integer;
    Text: string;
  end;

  TMdLook = record
    Size, LineHeight: Double;
    Bold, Strike: Boolean;
    Color: TColor;
  end;

  TMdLayout = class
  private
    FBox: TMdBox;
    FMeasure: TVectorCanvas;
    FWidths: TFPHashList;
    FY, FMargin: Double;
    FAtStart: Boolean;
    FPageRoom: Double;
    FFontName: string;
    FOnPicture: TMdPictureEvent;
    procedure AddShape(Kind: TMdShapeKind; X, Y, Width, Height, Radius: Double;
      Fill: TColor; Border: TColor = clNone; LineWidth: Double = 1);
    function AddLine(Leaf: TMdNode; X, Room: Double): Integer;
    procedure AddSign(const Text: string; X, Right, Baseline: Double; const Look: TMdLook);
    procedure Space(Margin: Double);
    procedure PlaceNode(Node: TMdNode; X, Room: Double; const Look: TMdLook; InItem: Boolean);
    procedure PlaceText(Leaf: TMdNode; X, Room: Double; const Look: TMdLook);
    procedure PlacePlain(Leaf: TMdNode; X, Room: Double; const Look: TMdLook);
    procedure PlaceList(Node: TMdNode; X, Room: Double; const Look: TMdLook);
    procedure PlaceTable(Node: TMdNode; X, Room: Double; const Look: TMdLook);
    procedure BreakLines(Leaf: TMdNode; const Pieces: array of TMdPiece; X, Room: Double;
      const Look: TMdLook; Align: TMdAlign);
    function PiecesOf(Leaf: TMdNode; const Look: TMdLook): TArray<TMdPiece>;
  public
    Typing: TMdTyping;
    constructor Create;
    destructor Destroy; override;
    function Place(Node: TMdNode; Room: Double): TMdBox;
    { The width of a text in the look of a piece }
    function WidthOf(const Piece: TMdPiece; const Text: string): Double;
    procedure SetFont(Canvas: TVectorCanvas; const Piece: TMdPiece);
    { The place of a byte of the text in its line }
    function XOf(const Line: TMdLine; Offset: Integer): Double;
    { The byte at a place in the line }
    function OffsetAt(const Line: TMdLine; X: Double): Integer;
    property FontName: string read FFontName write FFontName;
    property OnPicture: TMdPictureEvent read FOnPicture write FOnPicture;
  end;

function FollowsNote(Node: TMdNode): Boolean;

const
  MdBodySize = 16;
  MdLinkColor = TColor($DA690A);
  MdCodeGround = TColor($FAF8F6);
{$ifdef DARWIN}
  MdCodeFont = 'Menlo';
{$else}
  MdCodeFont = 'Consolas';
{$endif}

implementation

const
  BodyHeight = 1.75;
  HeadingSizes: array[1..6] of Double = (2, 1.5, 1.25, 1.1, 1, 1);
  InlineGround = TColor($F0EEED);
  MarkGround = TColor($8DF3FF);
  RedactGround = TColor($EAEAFB);

  { What is between a text and the letters below its line, as a part of the size }
  Descent = 0.24;
  Ascent = 0.92;

function ChipPadding(const Piece: TMdPiece): Double;
begin
  { The number of a note has no frame. }
  if Copy(Piece.Link, 1, 2) = '[^' then
    Result := 1
  else
    Result := 5;
end;

function FollowsNote(Node: TMdNode): Boolean;
begin
  Result := (Node.Index > 0) and (Node.Parent[Node.Index - 1].Kind = nkFootnote);
end;

constructor TMdLayout.Create;
begin
  inherited Create;
  FMeasure := TVectorCanvas.Create(nil);
  FWidths := TFPHashList.Create;
  FFontName := DefaultFontName;
end;

destructor TMdLayout.Destroy;
var
  I: Integer;
begin
  for I := 0 to FWidths.Count - 1 do
    Dispose(PDouble(FWidths[I]));
  FWidths.Free;
  FMeasure.Free;
  inherited Destroy;
end;

procedure TMdLayout.SetFont(Canvas: TVectorCanvas; const Piece: TMdPiece);
var
  Style: TFontStyles;
begin
  Style := [];
  if Piece.Bold then
    Include(Style, fsBold);
  if Piece.Italic then
    Include(Style, fsItalic);
  Canvas.Font.Style := Style;
  if Piece.Mono then
    Canvas.Font.Name := MdCodeFont
  else
    Canvas.Font.Name := FFontName;
  Canvas.FontSize := Piece.FontSize;
end;

function TMdLayout.WidthOf(const Piece: TMdPiece; const Text: string): Double;
var
  Key: string;
  Known: PDouble;
  I: Integer;
begin
  if Text = '' then
    Exit(0);
  { A hash list takes no long names. }
  if Length(Text) > 60 then
  begin
    SetFont(FMeasure, Piece);
    Exit(FMeasure.TextWidth(Text));
  end;
  Key := Chr(33 + Ord(Piece.Bold) + 2 * Ord(Piece.Italic) + 4 * Ord(Piece.Mono)) +
    IntToStr(Round(Piece.FontSize * 100)) + ' ' + Text;
  Known := FWidths.Find(Key);
  if Known = nil then
  begin
    { So many different words are more than a document needs. }
    if FWidths.Count > 200000 then
    begin
      for I := 0 to FWidths.Count - 1 do
        Dispose(PDouble(FWidths[I]));
      FWidths.Clear;
    end;
    SetFont(FMeasure, Piece);
    New(Known);
    Known^ := FMeasure.TextWidth(Text);
    FWidths.Add(Key, Known);
  end;
  Result := Known^;
end;

function TMdLayout.XOf(const Line: TMdLine; Offset: Integer): Double;
var
  I: Integer;
begin
  Result := Line.X;
  for I := 0 to High(Line.Pieces) do
    with Line.Pieces[I] do
    begin
      if Offset < First then
        Exit;
      if IsTyping and (Offset = First) then
        Exit(X);
      if (Offset < First + Size) or ((Offset = First + Size) and (I = High(Line.Pieces))) then
      begin
        if Kind = pkText then
          Exit(X + WidthOf(Line.Pieces[I], Copy(Text, 1, Offset - First)));
        if (Offset = First) or (Kind = pkBreak) then
          Exit(X);
      end;
      Result := X + Width;
    end;
end;

function TMdLayout.OffsetAt(const Line: TMdLine; X: Double): Integer;
var
  I, At, Size: Integer;
  Left, Right: Double;
begin
  Result := Line.First;
  for I := 0 to High(Line.Pieces) do
  begin
    if Line.Pieces[I].IsTyping then
      Continue;
    if (Line.Pieces[I].Kind = pkBreak) or (X < Line.Pieces[I].X) then
      Exit(Line.Pieces[I].First);
    Result := Line.Pieces[I].First + Line.Pieces[I].Size;
    if X >= Line.Pieces[I].X + Line.Pieces[I].Width then
      Continue;
    if Line.Pieces[I].Kind <> pkText then
    begin
      if X < Line.Pieces[I].X + Line.Pieces[I].Width / 2 then
        Result := Line.Pieces[I].First;
      Exit;
    end;
    At := 0;
    Left := Line.Pieces[I].X;
    while At < Length(Line.Pieces[I].Text) do
    begin
      CodeAt(Line.Pieces[I].Text, At + 1, Size);
      { Signs that belong to the character before them }
      while (At + Size < Length(Line.Pieces[I].Text)) and
        (Line.Pieces[I].Text[At + Size + 1] in [#$CC, #$CD]) do
        Inc(Size, 2);
      Right := Line.Pieces[I].X + WidthOf(Line.Pieces[I],
        Copy(Line.Pieces[I].Text, 1, At + Size));
      if X < (Left + Right) / 2 then
        Exit(Line.Pieces[I].First + At);
      Left := Right;
      Inc(At, Size);
    end;
    Exit;
  end;
  { In a line that goes on, the place behind its last space is already in the next one. }
  if (Result = Line.Behind) and Line.GoesOn and (Length(Line.Pieces) > 0) and
    EndsStr(' ', Line.Pieces[High(Line.Pieces)].Text) then
    Dec(Result);
end;

procedure TMdLayout.AddShape(Kind: TMdShapeKind; X, Y, Width, Height, Radius: Double;
  Fill, Border: TColor; LineWidth: Double);
var
  Shape: TMdShape;
begin
  Shape := Default(TMdShape);
  Shape.Kind := Kind;
  Shape.X := X;
  Shape.Y := Y;
  Shape.Width := Width;
  Shape.Height := Height;
  Shape.Radius := Radius;
  Shape.Fill := Fill;
  Shape.Border := Border;
  Shape.LineWidth := LineWidth;
  if FBox.ShapeCount = Length(FBox.Shapes) then
    SetLength(FBox.Shapes, 2 * FBox.ShapeCount + 4);
  FBox.Shapes[FBox.ShapeCount] := Shape;
  Inc(FBox.ShapeCount);
end;

function TMdLayout.AddLine(Leaf: TMdNode; X, Room: Double): Integer;
begin
  if FBox.LineCount = Length(FBox.Lines) then
    SetLength(FBox.Lines, 2 * FBox.LineCount + 2);
  Result := FBox.LineCount;
  Inc(FBox.LineCount);
  FBox.Lines[Result] := Default(TMdLine);
  FBox.Lines[Result].Leaf := Leaf;
  FBox.Lines[Result].X := X;
  FBox.Lines[Result].Room := Room;
  FBox.Lines[Result].Top := FY;
end;

{ A text that is not part of the document, at X or left of Right }
procedure TMdLayout.AddSign(const Text: string; X, Right, Baseline: Double; const Look: TMdLook);
var
  Index: Integer;
  Piece: TMdPiece;
begin
  Piece := Default(TMdPiece);
  Piece.Text := Text;
  Piece.FontSize := Look.Size;
  Piece.Color := Look.Color;
  Piece.Ground := clNone;
  Piece.Width := WidthOf(Piece, Text);
  Piece.X := X;
  if Right > 0 then
    Piece.X := Right - Piece.Width;
  Piece.Baseline := Baseline;
  Index := AddLine(nil, Piece.X, Piece.Width);
  FBox.Lines[Index].Top := Baseline - Look.Size;
  FBox.Lines[Index].Height := Look.Size;
  SetLength(FBox.Lines[Index].Pieces, 1);
  FBox.Lines[Index].Pieces[0] := Piece;
end;

{ Of two margins that meet only the larger one counts. }
procedure TMdLayout.Space(Margin: Double);
begin
  FMargin := Max(FMargin, Margin);
end;

function TMdLayout.PiecesOf(Leaf: TMdNode; const Look: TMdLook): TArray<TMdPiece>;
var
  I, At, Count, Cut, Wanted: Integer;
  Piece: TMdPiece;
  Span: TMdSpan;

  procedure Add(const Piece: TMdPiece);
  begin
    if Count = Length(Result) then
      SetLength(Result, 2 * Count + 4);
    Result[Count] := Piece;
    Inc(Count);
  end;

  procedure AddTyping(const Like: TMdPiece);
  var
    Typed: TMdPiece;
  begin
    Typed := Like;
    Typed.Kind := pkText;
    Typed.First := Typing.Offset;
    Typed.Size := 0;
    Typed.Text := Typing.Text;
    Typed.Underline := True;
    Typed.IsTyping := True;
    Add(Typed);
  end;

begin
  Result := nil;
  Count := 0;
  At := 0;
  Piece := Default(TMdPiece);
  Piece.FontSize := Look.Size;
  Piece.Bold := Look.Bold;
  Piece.Color := Look.Color;
  Piece.Ground := clNone;
  for I := 0 to High(Leaf.Spans) do
  begin
    Span := Leaf.Spans[I];
    Piece := Default(TMdPiece);
    Piece.First := At;
    Piece.FontSize := Look.Size;
    Piece.Bold := Look.Bold or (mmBold in Span.Marks);
    Piece.Italic := mmItalic in Span.Marks;
    Piece.Strike := Look.Strike or (mmStrike in Span.Marks);
    Piece.Color := Look.Color;
    Piece.Ground := clNone;
    if mmHighlight in Span.Marks then
      Piece.Ground := MarkGround;
    if mmRedact in Span.Marks then
      Piece.Ground := RedactGround;
    if mmCode in Span.Marks then
    begin
      Piece.Mono := True;
      Piece.FontSize := Look.Size * 0.875;
      Piece.Ground := InlineGround;
    end;
    if Span.IsLink or (mmWiki in Span.Marks) then
    begin
      Piece.Color := MdLinkColor;
      Piece.Underline := True;
      Piece.Link := Span.Link;
      if mmWiki in Span.Marks then
        Piece.Link := '[[' + Span.Text;
    end;
    Piece.Text := Span.Text;
    Piece.Size := Length(ThingSign);
    case Span.Kind of
      skText: Piece.Size := Length(Span.Text);
      skBreak: Piece.Kind := pkBreak;
      skImage:
        begin
          Piece.Link := '';
          Piece.Kind := pkChip;
          if Assigned(FOnPicture) then
            Piece.Picture := FOnPicture(Span.Source);
          if Piece.Picture <> nil then
          begin
            Piece.Kind := pkPicture;
            Piece.Width := Piece.Picture.Width;
            Piece.Height := Piece.Picture.Height;
            { "300", or a part of the page such as "50%" }
            Wanted := StrToIntDef(StringReplace(StringReplace(Span.Width, 'px', '', []), '%', '',
              []), 0);
            if EndsStr('%', Span.Width) then
              Wanted := Round(FPageRoom * Wanted / 100);
            if Wanted > 0 then
            begin
              Piece.Height := Piece.Height * Wanted / Piece.Width;
              Piece.Width := Wanted;
            end;
          end
          else if Piece.Text = '' then
            Piece.Text := Span.Source;
        end;
      skFootnote:
        begin
          Piece.Kind := pkText;
          Piece.FontSize := Look.Size * 0.78;
          Piece.Color := MdLinkColor;
          Piece.Link := '[^' + Span.Text;
          Piece.Text := '[' + Span.Text + ']';
          Piece.Kind := pkChip;
        end;
      skMath, skEmbed:
        begin
          Piece.Kind := pkChip;
          Piece.Italic := Span.Kind = skMath;
          if Span.Kind = skEmbed then
            Piece.Text := '![[' + Span.Text + ']]';
        end;
      skTag:
        begin
          Piece.Kind := pkChip;
          Piece.Mono := True;
          Piece.FontSize := Look.Size * 0.75;
          Piece.Color := UiTertiary;
        end;
    end;
    Cut := -1;
    if (Typing.Leaf = Leaf) and (Typing.Offset >= At) and (Typing.Offset < At + Piece.Size) then
      Cut := Typing.Offset - At;
    if Cut > 0 then
    begin
      Piece.Text := Copy(Span.Text, 1, Cut);
      Piece.Size := Cut;
      Add(Piece);
      Piece.Text := Copy(Span.Text, Cut + 1, MaxInt);
      Piece.Size := Length(Piece.Text);
      Piece.First := At + Cut;
    end;
    if Cut >= 0 then
      AddTyping(Piece);
    Add(Piece);
    At := Piece.First + Piece.Size;
  end;
  if (Typing.Leaf = Leaf) and (Typing.Offset >= At) then
  begin
    Piece.Link := '';
    AddTyping(Piece);
  end;
  SetLength(Result, Count);
end;

{ Letters that a line may end before or behind }
function IsWide(Code: Cardinal): Boolean;
begin
  Result := (Code >= $1100) and ((Code <= $11FF) or ((Code >= $2E80) and (Code <= $D7FF)) or
    ((Code >= $F900) and (Code <= $FAFF)) or ((Code >= $FE30) and (Code <= $FE4F)) or
    ((Code >= $FF00) and (Code <= $FFEF)) or ((Code >= $1F300) and (Code <= $3FFFF)));
end;

{ They stay with the letter before them. }
function IsCloser(Code: Cardinal): Boolean;
begin
  case Code of
    Ord('!'), Ord(')'), Ord(','), Ord('.'), Ord(':'), Ord(';'), Ord('?'), Ord(']'), Ord('}'),
    Ord('%'), Ord(''''), Ord('"'), $2019, $201D, $2026, $3001, $3002, $3009, $300B, $300D, $300F,
    $3011, $3015, $30FC, $FF01, $FF09, $FF0C, $FF0E, $FF1A, $FF1B, $FF1F, $B7:
      Result := True;
  else
    Result := False;
  end;
end;

{ And these with the one behind them }
function IsOpener(Code: Cardinal): Boolean;
begin
  case Code of
    Ord('('), Ord('['), Ord('{'), Ord(''''), Ord('"'), $2018, $201C, $3008, $300A, $300C, $300E,
    $3010, $3014, $FF08:
      Result := True;
  else
    Result := False;
  end;
end;

type
  { A part of a piece that stays in one line }
  TAtom = record
    Piece, From, Size: Integer;
    Width: Double;
    IsSpace, CanBreak: Boolean;
  end;

procedure TMdLayout.BreakLines(Leaf: TMdNode; const Pieces: array of TMdPiece; X, Room: Double;
  const Look: TMdLook; Align: TMdAlign);
var
  Atoms: array of TAtom;
  Count, I, J, K, Size, First: Integer;
  Before: Cardinal;
  Used, Wide, LineHeight: Double;
  Behind: Integer;

  procedure AddAtom(Piece, From, Size: Integer; IsSpace, CanBreak: Boolean);
  begin
    if Count = Length(Atoms) then
      SetLength(Atoms, 2 * Count + 16);
    Atoms[Count].Piece := Piece;
    Atoms[Count].From := From;
    Atoms[Count].Size := Size;
    Atoms[Count].IsSpace := IsSpace;
    Atoms[Count].CanBreak := CanBreak;
    if Pieces[Piece].Kind = pkText then
      Atoms[Count].Width := WidthOf(Pieces[Piece], Copy(Pieces[Piece].Text, From + 1, Size));
    Inc(Count);
  end;

  procedure Cut(Index: Integer);
  var
    At, Start, Size: Integer;
    Code, Last: Cardinal;
    CanBreak, StartBreak: Boolean;
    Text: string;
  begin
    if Pieces[Index].Kind <> pkText then
    begin
      AddAtom(Index, 0, 0, False, True);
      with Pieces[Index] do
        if Kind = pkPicture then
          Atoms[Count - 1].Width := Min(Room, Width)
        else if Kind = pkChip then
          Atoms[Count - 1].Width := Min(Room, WidthOf(Pieces[Index], Text) + ChipPadding(Pieces[Index]) * 2);
      Before := $3000;
      Exit;
    end;
    Text := Pieces[Index].Text;
    At := 0;
    Start := 0;
    StartBreak := False;
    while At < Length(Text) do
    begin
      Code := CodeAt(Text, At + 1, Size);
      Last := Before;
      CanBreak := (Last = 32) or ((IsWide(Code) or IsWide(Last)) and not IsCloser(Code) and
        not IsOpener(Last) and (Last <> 0)) or ((Last = Ord('-')) and IsWordCode(Code));
      if (Code = 32) or (Code = 9) then
      begin
        if At > Start then
          AddAtom(Index, Start, At - Start, False, StartBreak);
        Start := At;
        while (At < Length(Text)) and (Text[At + 1] in [' ', #9]) do
          Inc(At);
        AddAtom(Index, Start, At - Start, True, False);
        Start := At;
        Before := 32;
        Continue;
      end;
      if At = Start then
        StartBreak := CanBreak
      else if CanBreak then
      begin
        AddAtom(Index, Start, At - Start, False, StartBreak);
        Start := At;
        StartBreak := True;
      end;
      Before := Code;
      Inc(At, Size);
    end;
    if At > Start then
      AddAtom(Index, Start, At - Start, False, StartBreak);
  end;

  { Makes a line of the atoms }
  procedure Finish(First, Last: Integer);
  var
    Line, N, I: Integer;
    Left, Up, Down, Shift: Double;
    Piece: TMdPiece;
  begin
    Line := AddLine(Leaf, X, Room);
    FBox.Lines[Line].First := Behind;
    SetLength(FBox.Lines[Line].Pieces, Last - First + 1);
    N := 0;
    Left := X;
    Up := 0;
    Down := 0;
    for I := First to Last do
    begin
      Piece := Pieces[Atoms[I].Piece];
      if (N > 0) and (I > First) and (Atoms[I].Piece = Atoms[I - 1].Piece) and
        (Piece.Kind = pkText) then
      begin
        with FBox.Lines[Line].Pieces[N - 1] do
        begin
          Text := Text + Copy(Piece.Text, Atoms[I].From + 1, Atoms[I].Size);
          if not IsTyping then
            Inc(Size, Atoms[I].Size);
        end;
        Continue;
      end;
      Piece.Width := Atoms[I].Width;
      if Piece.Kind = pkText then
      begin
        Piece.Text := Copy(Piece.Text, Atoms[I].From + 1, Atoms[I].Size);
        if not Piece.IsTyping then
        begin
          Inc(Piece.First, Atoms[I].From);
          Piece.Size := Atoms[I].Size;
        end;
      end
      else if Piece.Kind = pkPicture then
      begin
        Piece.Height := Piece.Height * Piece.Width / Max(1, Pieces[Atoms[I].Piece].Width);
        Up := Max(Up, Piece.Height);
        Down := Look.Size * Descent;
      end;
      FBox.Lines[Line].Pieces[N] := Piece;
      Inc(N);
    end;
    SetLength(FBox.Lines[Line].Pieces, N);
    for I := 0 to N - 1 do
      with FBox.Lines[Line].Pieces[I] do
      begin
        X := Left;
        if Kind = pkText then
          Width := WidthOf(FBox.Lines[Line].Pieces[I], Text);
        Left := Left + Width;
        Behind := First + Size;
      end;
    FBox.Lines[Line].Behind := Behind;
    FBox.Lines[Line].GoesOn := Last < Count - 1;
    { The letters stand in the middle of the line. }
    LineHeight := Look.Size * Look.LineHeight;
    Shift := (LineHeight - Look.Size * (Ascent + Descent)) / 2 + Look.Size * Ascent;
    if Up + 2 > Shift then
    begin
      Shift := Up + 2;
      LineHeight := Max(LineHeight, Shift + Down + 2);
    end;
    FBox.Lines[Line].Height := LineHeight;
    for I := 0 to N - 1 do
      FBox.Lines[Line].Pieces[I].Baseline := FY + Shift;
    { A line can stand at the right or in the middle. }
    if Align in [maCenter, maRight] then
    begin
      Shift := Max(0, Room - (Left - X));
      if Align = maCenter then
        Shift := Shift / 2;
      FBox.Lines[Line].X := X + Shift;
      for I := 0 to N - 1 do
        FBox.Lines[Line].Pieces[I].X := FBox.Lines[Line].Pieces[I].X + Shift;
    end;
    FY := FY + LineHeight;
  end;

begin
  Count := 0;
  Atoms := nil;
  Before := 0;
  Behind := 0;
  for I := 0 to High(Pieces) do
    Cut(I);
  First := 0;
  Used := 0;
  I := 0;
  while I < Count do
  begin
    { The atoms that have to stay together }
    J := I;
    Wide := Atoms[I].Width;
    while (J + 1 < Count) and not Atoms[J + 1].CanBreak and not Atoms[J + 1].IsSpace and
      not Atoms[I].IsSpace do
    begin
      Inc(J);
      Wide := Wide + Atoms[J].Width;
    end;
    if (Used + Wide > Room + 0.5) and not Atoms[I].IsSpace then
    begin
      if I > First then
      begin
        Finish(First, I - 1);
        First := I;
        Used := 0;
      end;
      if (Wide > Room + 0.5) and (Pieces[Atoms[I].Piece].Kind = pkText) and (Atoms[I].Size > 1) and
        (Atoms[I].Width > Room) then
      begin
        { A word that is wider than the page is cut. }
        K := 0;
        while K < Atoms[I].Size do
        begin
          CodeAt(Pieces[Atoms[I].Piece].Text, Atoms[I].From + K + 1, Size);
          if (K > 0) and (WidthOf(Pieces[Atoms[I].Piece], Copy(Pieces[Atoms[I].Piece].Text,
            Atoms[I].From + 1, K + Size)) > Room) then
            Break;
          Inc(K, Size);
        end;
        if K < Atoms[I].Size then
        begin
          if Count = Length(Atoms) then
            SetLength(Atoms, Count + 16);
          for J := Count downto I + 1 do
            Atoms[J] := Atoms[J - 1];
          Inc(Count);
          Atoms[I].Size := K;
          Inc(Atoms[I + 1].From, K);
          Dec(Atoms[I + 1].Size, K);
          Atoms[I + 1].Width := WidthOf(Pieces[Atoms[I + 1].Piece],
            Copy(Pieces[Atoms[I + 1].Piece].Text, Atoms[I + 1].From + 1, Atoms[I + 1].Size));
          Atoms[I + 1].CanBreak := True;
          Finish(I, I);
          First := I + 1;
          I := First;
          Continue;
        end;
      end
      else if (Wide > Room + 0.5) and (J > I) then
      begin
        { Several looks in one word: the line ends between them. }
        J := I;
        Atoms[I + 1].CanBreak := True;
        Wide := Atoms[I].Width;
      end;
    end;
    Used := Used + Wide;
    if Pieces[Atoms[I].Piece].Kind = pkBreak then
    begin
      Finish(First, I);
      First := I + 1;
      Used := 0;
    end;
    I := J + 1;
  end;
  if (First < Count) or (FBox.LineCount = 0) or (First = 0) or
    (Pieces[Atoms[Count - 1].Piece].Kind = pkBreak) then
    Finish(First, Count - 1);
end;

procedure TMdLayout.PlaceText(Leaf: TMdNode; X, Room: Double; const Look: TMdLook);
begin
  BreakLines(Leaf, PiecesOf(Leaf, Look), X, Room, Look, Leaf.Align);
end;

{ The lines of code, which are cut where the page ends }
procedure TMdLayout.PlacePlain(Leaf: TMdNode; X, Room: Double; const Look: TMdLook);
var
  Line, Text, Shown: string;
  At, Next, Start, Index, I: Integer;
  Pieces: TArray<TMdPiece>;
  Piece: TMdPiece;
begin
  Text := Leaf.Text;
  At := 0;
  repeat
    Next := At;
    while (Next < Length(Text)) and (Text[Next + 1] <> #10) do
      Inc(Next);
    Line := Copy(Text, At + 1, Next - At);
    Piece := Default(TMdPiece);
    Piece.First := At;
    Piece.Size := Length(Line);
    Piece.Text := Line;
    Piece.Mono := True;
    Piece.FontSize := Look.Size;
    Piece.Color := Look.Color;
    Piece.Ground := clNone;
    Pieces := nil;
    if (Typing.Leaf = Leaf) and (Typing.Offset >= At) and (Typing.Offset <= Next) then
    begin
      Start := Typing.Offset - At;
      Shown := Line;
      SetLength(Pieces, 3);
      Pieces[0] := Piece;
      Pieces[0].Text := Copy(Shown, 1, Start);
      Pieces[0].Size := Start;
      Pieces[1] := Piece;
      Pieces[1].First := Typing.Offset;
      Pieces[1].Size := 0;
      Pieces[1].Text := Typing.Text;
      Pieces[1].IsTyping := True;
      Pieces[1].Underline := True;
      Pieces[2] := Piece;
      Pieces[2].First := Typing.Offset;
      Pieces[2].Size := Length(Line) - Start;
      Pieces[2].Text := Copy(Shown, Start + 1, MaxInt);
    end
    else if Line <> '' then
    begin
      SetLength(Pieces, 1);
      Pieces[0] := Piece;
    end;
    Index := FBox.LineCount;
    BreakLines(Leaf, Pieces, X, Room, Look, maNone);
    for I := Index to FBox.LineCount - 1 do
      if Length(Pieces) = 0 then
      begin
        FBox.Lines[I].First := At;
        FBox.Lines[I].Behind := At;
      end
      else if I = Index then
        FBox.Lines[I].First := At;
    At := Next + 1;
  until Next >= Length(Text);
end;

procedure TMdLayout.PlaceList(Node: TMdNode; X, Room: Double; const Look: TMdLook);
var
  I, K, Line, Level: Integer;
  Item, Outer: TMdNode;
  Indent, Baseline, Top: Double;
  Inner: TMdLook;
begin
  Indent := 1.6 * Look.Size;
  if Node.Kind = nkTasks then
    Indent := 0.4 * Look.Size + 21;
  Level := 0;
  Outer := Node.Parent;
  while Outer <> nil do
  begin
    if Outer.Kind = nkBullets then
      Inc(Level);
    Outer := Outer.Parent;
  end;
  for I := 0 to Node.Count - 1 do
  begin
    Item := Node[I];
    Inner := Look;
    if (Node.Kind = nkTasks) and Item.Checked then
    begin
      Inner.Color := UiMuted;
      Inner.Strike := True;
    end;
    Line := FBox.LineCount;
    Top := FY;
    for K := 0 to Item.Count - 1 do
      PlaceNode(Item[K], X + Indent, Room - Indent, Inner, True);
    { The sign of the item stands beside its first line. }
    Baseline := Top + Look.Size * 1.3;
    if Line < FBox.LineCount then
      Baseline := FBox.Lines[Line].Top + Look.Size *
        ((Look.LineHeight - Ascent - Descent) / 2 + Ascent);
    case Node.Kind of
      nkNumbers:
        AddSign(IntToStr(Node.Start + I) + '.', 0, X + Indent - 0.4 * Look.Size, Baseline, Look);
      nkBullets:
        begin
          Top := Baseline - 0.33 * Look.Size;
          case Min(Level, 2) of
            0: AddShape(skDisc, X + Indent - 14, Top - 3, 6, 6, 3, Look.Color);
            1: AddShape(skDisc, X + Indent - 14, Top - 3, 6, 6, 3, clNone, Look.Color);
          else
            AddShape(skBox, X + Indent - 14, Top - 3, 6, 6, 0, Look.Color);
          end;
        end;
      nkTasks:
        begin
          AddShape(skCheck, X + 0.4 * Look.Size, Baseline - 0.33 * Look.Size - 7, 14, 14, 3,
            UiSurface, TColor($79706B));
          with FBox.Shapes[FBox.ShapeCount - 1] do
          begin
            Leaf := Item;
            while (Leaf.Count > 0) and not (Leaf.Kind in LeafKinds) do
              Leaf := Leaf[0];
            IsChecked := Item.Checked;
            if IsChecked then
            begin
              Fill := UiAccent;
              Border := UiAccent;
            end;
          end;
        end;
    end;
  end;
end;

procedure TMdLayout.PlaceTable(Node: TMdNode; X, Room: Double; const Look: TMdLook);
const
  PadX = 10;
  PadY = 6;
var
  Wide, Left: array of Double;
  I, J, K, Columns, Rest: Integer;
  Sum, Free, Top, Bottom, Used, Share: Double;
  Cell: TMdLook;
  Pieces: TArray<TMdPiece>;
  IsFixed: array of Boolean;
  Changed: Boolean;
  Shape: Integer;
begin
  Columns := 0;
  for I := 0 to Node.Count - 1 do
    Columns := Max(Columns, Node[I].Count);
  if Columns = 0 then
    Exit;
  SetLength(Wide, Columns);
  SetLength(Left, Columns + 1);
  SetLength(IsFixed, Columns);
  for I := 0 to Node.Count - 1 do
    for J := 0 to Node[I].Count - 1 do
    begin
      Cell := Look;
      Cell.Bold := Look.Bold or Node[I][J].IsHeader;
      Pieces := PiecesOf(Node[I][J], Cell);
      Used := 0;
      for K := 0 to High(Pieces) do
        case Pieces[K].Kind of
          pkText: Used := Used + WidthOf(Pieces[K], Pieces[K].Text);
          pkPicture: Used := Used + Pieces[K].Width;
          pkChip: Used := Used + WidthOf(Pieces[K], Pieces[K].Text) + 2 * ChipPadding(Pieces[K]);
        else
          Wide[J] := Max(Wide[J], Used + 1);
          Used := 0;
        end;
      Wide[J] := Max(Wide[J], Used + 1);
    end;
  Sum := 0;
  for J := 0 to Columns - 1 do
  begin
    Wide[J] := Max(Wide[J], 24) + 2 * PadX;
    Sum := Sum + Wide[J];
  end;
  { The columns fill the page. Narrow ones keep their width when there is too little of it. }
  if Sum <= Room then
    for J := 0 to Columns - 1 do
      Wide[J] := Wide[J] * Room / Sum
  else
  begin
    Free := Room;
    Rest := Columns;
    repeat
      Changed := False;
      Share := Free / Max(1, Rest);
      for J := 0 to Columns - 1 do
        if not IsFixed[J] and (Wide[J] <= Share) then
        begin
          IsFixed[J] := True;
          Free := Free - Wide[J];
          Dec(Rest);
          Changed := True;
        end;
    until not Changed;
    Sum := 0;
    for J := 0 to Columns - 1 do
      if not IsFixed[J] then
        Sum := Sum + Sqrt(Wide[J]);
    Used := Free / Max(1, Rest);
    for J := 0 to Columns - 1 do
      if not IsFixed[J] then
        { Half of it in equal parts, the other half to those with more text }
        Wide[J] := Used / 2 + Free / 2 * Sqrt(Wide[J]) / Sum;
  end;
  Left[0] := X;
  for J := 0 to Columns - 1 do
    Left[J + 1] := Left[J] + Wide[J];
  for I := 0 to Node.Count - 1 do
  begin
    Top := FY;
    Shape := FBox.ShapeCount;
    for J := 0 to Columns - 1 do
      { Two cells share the line between them. }
      AddShape(skBox, Left[J], Top, Wide[J] + Ord(J < Columns - 1), 0, 0, clNone,
        UiBorderStrong);
    Bottom := Top + Look.Size * Look.LineHeight + 2 * PadY;
    for J := 0 to Node[I].Count - 1 do
    begin
      FY := Top + PadY;
      Cell := Look;
      Cell.Bold := Look.Bold or Node[I][J].IsHeader;
      if Node[I][J].IsHeader then
        FBox.Shapes[Shape + J].Fill := MdCodeGround;
      PlaceText(Node[I][J], Left[J] + PadX, Max(8, Wide[J] - 2 * PadX), Cell);
      Bottom := Max(Bottom, FY + PadY);
    end;
    for J := 0 to Columns - 1 do
      FBox.Shapes[Shape + J].Height := Bottom - Top + Ord(I < Node.Count - 1);
    FY := Bottom;
  end;
end;

procedure TMdLayout.PlaceNode(Node: TMdNode; X, Room: Double; const Look: TMdLook;
  InItem: Boolean);
var
  Inner: TMdLook;
  I, Shape, Index: Integer;
  Top, Margin, Side, Baseline: Double;

  procedure Begins(Margin: Double);
  begin
    Space(Margin);
    { The first margin meets that of the block above. }
    if FAtStart then
      FBox.MarginTop := FMargin
    else
      FY := FY + FMargin;
    FAtStart := False;
    FMargin := 0;
  end;

begin
  Inner := Look;
  Room := Max(Room, 20);
  case Node.Kind of
    nkParagraph:
      begin
        Margin := 0.6 * Look.Size;
        if InItem then
          Margin := 0.15 * Look.Size;
        Begins(Margin);
        PlaceText(Node, X, Room, Look);
        FMargin := Margin;
      end;
    nkHeading:
      begin
        Inner.Size := Look.Size * HeadingSizes[EnsureRange(Node.Level, 1, 6)];
        Inner.LineHeight := 1.3;
        Inner.Bold := True;
        Begins(1.4 * Inner.Size);
        PlaceText(Node, X, Room, Inner);
        if Node.Level = 1 then
        begin
          FY := FY + 0.25 * Inner.Size;
          AddShape(skBox, X, FY, Room, 1, 0, UiBorder);
          FY := FY + 1;
        end;
        FMargin := 0.5 * Inner.Size;
      end;
    nkQuote:
      begin
        Margin := 0.8 * Look.Size;
        Begins(Margin);
        Shape := FBox.ShapeCount;
        AddShape(skBox, X, FY, 3, 0, 0, UiBorderStrong);
        Top := FY;
        FY := FY + 0.1 * Look.Size;
        Inner.Color := UiSecondary;
        for I := 0 to Node.Count - 1 do
          PlaceNode(Node[I], X + 3 + Look.Size, Room - 3 - 2 * Look.Size, Inner, False);
        FY := FY + FMargin + 0.1 * Look.Size;
        FBox.Shapes[Shape].Height := FY - Top;
        FMargin := Margin;
      end;
    nkBullets, nkNumbers, nkTasks:
      begin
        Margin := 0;
        if not InItem then
          Margin := 0.6 * Look.Size;
        Space(Margin);
        PlaceList(Node, X, Room, Look);
        Space(Margin);
      end;
    nkCode, nkMath, nkHtml:
      begin
        Margin := 0.8 * Look.Size;
        Begins(Margin);
        Shape := FBox.ShapeCount;
        AddShape(skBox, X, FY, Room, 0, 8, MdCodeGround, UiBorder);
        Top := FY;
        FY := FY + 13;
        Inner.Size := 0.85 * Look.Size;
        Inner.LineHeight := 1.6;
        if Node.Kind <> nkCode then
          Inner.Color := UiSecondary;
        if (Node.Name <> '') or (Node.Kind <> nkCode) then
        begin
          Inner.Size := 11;
          if Node.Kind = nkMath then
            AddSign('수식', 0, X + Room - 12, FY + 5, Inner)
          else if Node.Kind = nkHtml then
            AddSign('HTML', 0, X + Room - 12, FY + 5, Inner)
          else
          begin
            Inner.Color := UiTertiary;
            AddSign(Node.Name, 0, X + Room - 12, FY + 5, Inner);
            Inner.Color := Look.Color;
          end;
          Inner.Size := 0.85 * Look.Size;
        end;
        PlacePlain(Node, X + 17, Room - 34, Inner);
        FY := FY + 13;
        FBox.Shapes[Shape].Height := FY - Top;
        FMargin := Margin;
      end;
    nkRule:
      begin
        Margin := 1.6 * Look.Size;
        Begins(Margin);
        AddShape(skBox, X, FY, Room, 2, 0, UiBorder);
        Index := AddLine(Node, X, Room);
        FBox.Lines[Index].Top := FY - 9;
        FBox.Lines[Index].Height := 20;
        FY := FY + 2;
        FMargin := Margin;
      end;
    nkTable:
      begin
        Margin := 0.8 * Look.Size;
        Begins(Margin);
        PlaceTable(Node, X, Room, Look);
        FMargin := Margin;
      end;
    nkFootnote:
      begin
        if not FollowsNote(Node) then
        begin
          Begins(8);
          AddShape(skBox, X, FY, Room, 1, 0, UiBorder);
          FY := FY + 9;
        end;
        Begins(0);
        Inner.Size := 0.92 * Look.Size;
        Inner.Color := UiSecondary;
        Baseline := FY + Inner.Size * (0.15 + (Inner.LineHeight - Ascent - Descent) / 2 + Ascent);
        AddSign('[' + Node.Name + ']', X, 0, Baseline, Inner);
        Side := FBox.Lines[FBox.LineCount - 1].Room + 6;
        for I := 0 to Node.Count - 1 do
          PlaceNode(Node[I], X + Side, Room - Side, Inner, True);
      end;
  else
    for I := 0 to Node.Count - 1 do
      PlaceNode(Node[I], X, Room, Look, InItem);
  end;
end;

function TMdLayout.Place(Node: TMdNode; Room: Double): TMdBox;
var
  Look: TMdLook;
begin
  Result := TMdBox.Create;
  FBox := Result;
  FBox.Stamp := Node.Stamp;
  FBox.FollowsNote := FollowsNote(Node);
  FY := 0;
  FMargin := 0;
  FAtStart := True;
  FPageRoom := Room;
  Look := Default(TMdLook);
  Look.Size := MdBodySize;
  Look.LineHeight := BodyHeight;
  Look.Color := UiText;
  PlaceNode(Node, 0, Room, Look, False);
  FBox.Height := FY;
  FBox.MarginBottom := FMargin;
  FBox := nil;
end;

end.
