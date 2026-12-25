{ The text of a page: where each letter stands, which of them make a line, what is selected
  between two places, and where words are found. All places are in the space of the page. }
unit Office.Pdf.Text;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Office.Pdf.Objects, Office.Pdf.Raster, Office.Pdf.Fonts, Office.Pdf.Colors,
  Office.Pdf.Content;

type
  { The four corners, beginning at the lower left one as the letters stand }
  TPdfQuad = record
    X, Y: array[0..3] of Double;
    function Left: Double;
    function Right: Double;
    function Bottom: Double;
    function Top: Double;
    function Holds(PX, PY: Double): Boolean;
  end;
  TPdfQuads = array of TPdfQuad;

  TPdfLetter = record
    { In UTF-8. A letter may stand for several, as fi does. }
    Text: string;
    { From the size 1 to the page }
    Matrix: TPdfMatrix;
    Width: Double;
    Font: TPdfFont;
    Color: TRgba;
    { Space between words that the page only leaves free }
    IsMade: Boolean;
    IsVertical: Boolean;
    IsHidden: Boolean;
    { Written by this program in place of others, and so at the end of the contents }
    IsEdited: Boolean;
    { Which line it belongs to }
    Line: Integer;
    { Where it comes from, when it is in the contents of the page itself: the operator, the part
      of its array or -1, and its bytes there. Below 0 within a form. }
    OpFrom, OpTill, Part, ByteFrom, ByteTill: Integer;
    function Quad: TPdfQuad;
    function Size: Double;
  end;

  PPdfLetter = ^TPdfLetter;

  TPdfLine = record
    First, Last: Integer;
    X1, Y1, X2, Y2: Double;
    { Of the letters, on average }
    Size: Double;
  end;

  { A picture as it stands on the page }
  TPdfPlaced = record
    Stream: TPdfObj;
    IsInline: Boolean;
    Matrix: TPdfMatrix;
    OpFrom, OpTill: Integer;
    { Within a form of the page }
    IsDeep: Boolean;
    function Left: Double;
    function Right: Double;
    function Bottom: Double;
    function Top: Double;
  end;

  { Lines that are drawn, for tables: upright and level ones, and filled rectangles }
  TPdfRule = record
    X1, Y1, X2, Y2: Double;
    IsFill: Boolean;
    Color: TRgba;
  end;

  TPdfFound = record
    First, Last: Integer;
  end;

  TPdfPageText = class
  private
    procedure MakeLines;
    procedure PutBack;
    procedure TurnBackward;
  public
    Letters: array of TPdfLetter;
    Lines: array of TPdfLine;
    Pictures: array of TPdfPlaced;
    Rules: array of TPdfRule;
    constructor Create(Store: TPdfStore; Page: TPdfObj);
    { The letters between two of them, with ends of lines }
    function TextOf(First, Last: Integer): string;
    function LineText(Line: Integer): string;
    { The letter at a place, or the nearest one when IsNear is set. -1 when there is none. }
    function LetterAt(X, Y: Double; IsNear: Boolean): Integer;
    { Where the cursor would stand between letters: the number of the one behind it }
    function PlaceAt(X, Y: Double): Integer;
    { One piece for each line }
    function Quads(First, Last: Integer): TPdfQuads;
    procedure WordAt(Index: Integer; out First, Last: Integer);
    { All places, one behind the other. Spaces and ends of lines count alike. }
    function Find(const What: string; MatchCase, WholeWords: Boolean): TArray<TPdfFound>;
  end;

{ Letters that are written without spaces between words }
function IsWide(const Text: string): Boolean;
{ These and Korean ones, whose words may be broken anywhere }
function IsEastAsian(const Text: string): Boolean;
const
  { The name of the mark around text that was written in place of other text }
  EditMark = 'AOEdit';

function UnitQuad(const M: TPdfMatrix; X1, Y1, X2, Y2: Double): TPdfQuad;

implementation

uses
  Math, Office.Pdf.Names;

type
  TReader = class(TPdfRunner)
  private
    FText: TPdfPageText;
    FCount, FPictures, FRules: Integer;
    { For each mark that is open: the first letter within it, and what is said instead of them }
    FMarks: array of Integer;
    FSaid: array of string;
    { How many marks are open that tell of edited text }
    FEdits: Integer;
    FIsEdit: array of Boolean;
    procedure AddRule(X1, Y1, X2, Y2: Double; IsFill: Boolean; Color: TRgba);
  protected
    procedure MarkBegins(const Tag: string; Info: TPdfObj); override;
    procedure MarkEnds; override;
    procedure DrawGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix); override;
    procedure DrawPicture(Stream: TPdfObj; IsInline: Boolean); override;
    procedure FillPath(EvenOdd: Boolean); override;
    procedure StrokePath; override;
  end;

function TPdfQuad.Left: Double;
begin
  Result := Min(Min(X[0], X[1]), Min(X[2], X[3]));
end;

function TPdfQuad.Right: Double;
begin
  Result := Max(Max(X[0], X[1]), Max(X[2], X[3]));
end;

function TPdfQuad.Bottom: Double;
begin
  Result := Min(Min(Y[0], Y[1]), Min(Y[2], Y[3]));
end;

function TPdfQuad.Top: Double;
begin
  Result := Max(Max(Y[0], Y[1]), Max(Y[2], Y[3]));
end;

function TPdfQuad.Holds(PX, PY: Double): Boolean;
var
  I, K, Side: Integer;
  C: Double;
begin
  Side := 0;
  for I := 0 to 3 do
  begin
    K := (I + 1) and 3;
    C := (X[K] - X[I]) * (PY - Y[I]) - (Y[K] - Y[I]) * (PX - X[I]);
    if C > 1E-9 then
      Side := Side or 1
    else if C < -1E-9 then
      Side := Side or 2;
  end;
  Result := Side <> 3;
end;

function UnitQuad(const M: TPdfMatrix; X1, Y1, X2, Y2: Double): TPdfQuad;
begin
  M.Apply(X1, Y1, Result.X[0], Result.Y[0]);
  M.Apply(X2, Y1, Result.X[1], Result.Y[1]);
  M.Apply(X2, Y2, Result.X[2], Result.Y[2]);
  M.Apply(X1, Y2, Result.X[3], Result.Y[3]);
end;

function TPdfLetter.Quad: TPdfQuad;
begin
  if Font = nil then Exit(UnitQuad(Matrix, 0, -0.2, Width, 0.8));
  if IsVertical then
    Result := UnitQuad(Matrix, 0, -0.12, Max(Width, 0.5), 0.88)
  else
    Result := UnitQuad(Matrix, 0, Font.Descent, Width, Font.Ascent);
end;

function TPdfLetter.Size: Double;
begin
  Result := Sqrt(Sqr(Matrix.C) + Sqr(Matrix.D));
end;

function CornerOf(const M: TPdfMatrix; WantsMax, IsY: Boolean): Double;
var
  Q: TPdfQuad;
begin
  Q := UnitQuad(M, 0, 0, 1, 1);
  if IsY then
    if WantsMax then
      Result := Q.Top
    else
      Result := Q.Bottom
  else if WantsMax then
    Result := Q.Right
  else
    Result := Q.Left;
end;

function TPdfPlaced.Left: Double;
begin
  Result := CornerOf(Matrix, False, False);
end;

function TPdfPlaced.Right: Double;
begin
  Result := CornerOf(Matrix, True, False);
end;

function TPdfPlaced.Bottom: Double;
begin
  Result := CornerOf(Matrix, False, True);
end;

function TPdfPlaced.Top: Double;
begin
  Result := CornerOf(Matrix, True, True);
end;

{ TReader }

procedure TReader.MarkBegins(const Tag: string; Info: TPdfObj);
begin
  SetLength(FMarks, Length(FMarks) + 1);
  SetLength(FSaid, Length(FMarks));
  SetLength(FIsEdit, Length(FMarks));
  FIsEdit[High(FIsEdit)] := Tag = EditMark;
  Inc(FEdits, Ord(Tag = EditMark));
  FMarks[High(FMarks)] := -1;
  if Info.Get('ActualText').Kind = pkString then
  begin
    FMarks[High(FMarks)] := FCount;
    FSaid[High(FSaid)] := Info.Get('ActualText').Text;
  end;
end;

procedure TReader.MarkEnds;
var
  First, I, N, P, Before, Till: Integer;
  Said: string;
  Places: array of Integer;
  C: LongWord;
begin
  if FMarks = nil then Exit;
  First := FMarks[High(FMarks)];
  Said := FSaid[High(FSaid)];
  Dec(FEdits, Ord(FIsEdit[High(FIsEdit)]));
  SetLength(FIsEdit, High(FIsEdit));
  SetLength(FMarks, High(FMarks));
  SetLength(FSaid, Length(FMarks));
  if (First < 0) or (First >= FCount) then Exit;
  { The characters are spread over the letters. }
  Places := nil;
  P := 1;
  while P <= Length(Said) do
  begin
    SetLength(Places, Length(Places) + 1);
    Places[High(Places)] := P;
    Before := P;
    C := NextCode(Said, P);
    { Soft hyphens and marks for the order }
    if (C = $AD) or (C = $FEFF) or (C < 32) then
    begin
      Delete(Said, Before, P - Before);
      P := Before;
      SetLength(Places, High(Places));
    end;
  end;
  N := FCount - First;
  for I := 0 to N - 1 do
  begin
    P := I * Length(Places) div N;
    Till := (I + 1) * Length(Places) div N;
    if Length(Places) < N then
    begin
      P := Min(I, Length(Places));
      Till := Min(I + 1, Length(Places));
    end;
    if P >= Till then
      FText.Letters[First + I].Text := ''
    else if Till = Length(Places) then
      FText.Letters[First + I].Text := Copy(Said, Places[P], MaxInt)
    else
      FText.Letters[First + I].Text := Copy(Said, Places[P], Places[Till] - Places[P]);
  end;
end;

procedure TReader.DrawGlyph(Glyph: TPdfGlyph; const M: TPdfMatrix);
var
  L: TPdfLetter;
  I: Integer;
  Q: ^TPdfLetter;
begin
  if (Glyph.Text = '') and (Glyph.Width = 0) then Exit;
  L := Default(TPdfLetter);
  L.Text := Glyph.Text;
  { Signs for control say nothing. }
  if (Length(L.Text) = 1) and (L.Text[1] < ' ') then
    L.Text := '';
  L.Matrix := M;
  L.Width := Glyph.Width;
  L.Font := State.Font;
  L.Color := State.Fill.Color;
  L.IsVertical := State.Font.IsVertical;
  L.IsEdited := FEdits > 0;
  L.IsHidden := State.TextMode = 3;
  L.OpFrom := -1;
  L.Part := -1;
  if FormDepth = 0 then
  begin
    L.OpFrom := OpFrom;
    L.OpTill := OpTill;
    L.Part := ShowIndex;
    L.ByteFrom := ShowFrom;
    L.ByteTill := ShowTill;
  end;
  { Some programs draw letters twice to make them bold. }
  if Trim(L.Text) <> '' then
    for I := FCount - 1 downto Max(0, FCount - 200) do
    begin
      Q := @FText.Letters[I];
      if (Q.Text = L.Text) and (Abs(Q.Matrix.E - M.E) < 0.15 * L.Size * Max(L.Width, 0.2)) and
        (Abs(Q.Matrix.F - M.F) < 0.1 * L.Size) and (Abs(Q.Size - L.Size) < 0.1 * L.Size) and
        (Q.OpFrom <> L.OpFrom) then
      begin
        L.Text := '';
        Break;
      end;
    end;
  if FCount = Length(FText.Letters) then
    SetLength(FText.Letters, FCount * 2 + 256);
  FText.Letters[FCount] := L;
  Inc(FCount);
end;

procedure TReader.DrawPicture(Stream: TPdfObj; IsInline: Boolean);
begin
  if FPictures = Length(FText.Pictures) then
    SetLength(FText.Pictures, FPictures * 2 + 8);
  FText.Pictures[FPictures].Stream := Stream;
  { What is within the contents does not outlive this. }
  if IsInline then
    FText.Pictures[FPictures].Stream := nil;
  FText.Pictures[FPictures].IsInline := IsInline;
  FText.Pictures[FPictures].Matrix := State.Matrix;
  FText.Pictures[FPictures].OpFrom := OpFrom;
  FText.Pictures[FPictures].OpTill := OpTill;
  FText.Pictures[FPictures].IsDeep := FormDepth > 0;
  Inc(FPictures);
end;

procedure TReader.AddRule(X1, Y1, X2, Y2: Double; IsFill: Boolean; Color: TRgba);
begin
  if FRules > 50000 then Exit;
  if FRules = Length(FText.Rules) then
    SetLength(FText.Rules, FRules * 2 + 32);
  FText.Rules[FRules].X1 := Min(X1, X2);
  FText.Rules[FRules].Y1 := Min(Y1, Y2);
  FText.Rules[FRules].X2 := Max(X1, X2);
  FText.Rules[FRules].Y2 := Max(Y1, Y2);
  FText.Rules[FRules].IsFill := IsFill;
  FText.Rules[FRules].Color := Color;
  Inc(FRules);
end;

procedure TReader.FillPath(EvenOdd: Boolean);
var
  I, P: Integer;
  Part: TPdfPath;
  X1, Y1, X2, Y2: Double;

  procedure Flush;
  begin
    if Part.IsRect(X1, Y1, X2, Y2) then
    begin
      Part.Bounds(State.Matrix, X1, Y1, X2, Y2);
      AddRule(X1, Y1, X2, Y2, True, State.Fill.Color);
    end;
    Part.Clear;
  end;

begin
  if (Path.VerbCount > 20000) or (State.Fill.Space.Kind = skPattern) then Exit;
  Part := Default(TPdfPath);
  P := 0;
  for I := 0 to Path.VerbCount - 1 do
    case Path.Verbs[I] of
      pvMove:
        begin
          Flush;
          Part.Move(Path.Points[P], Path.Points[P + 1]);
          Inc(P, 2);
        end;
      pvLine:
        begin
          Part.Line(Path.Points[P], Path.Points[P + 1]);
          Inc(P, 2);
        end;
      pvCurve:
        begin
          Part.Curve(Path.Points[P], Path.Points[P + 1], Path.Points[P + 2], Path.Points[P + 3],
            Path.Points[P + 4], Path.Points[P + 5]);
          Inc(P, 6);
        end;
      pvClose: Part.Close;
    end;
  Flush;
end;

procedure TReader.StrokePath;
var
  I, P: Integer;
  X, Y, SX, SY, NX, NY: Double;

  procedure Line;
  begin
    if (Abs(X - NX) < 0.5) or (Abs(Y - NY) < 0.5) then
      AddRule(X, Y, NX, NY, False, State.Stroke.Color);
  end;

begin
  if Path.VerbCount > 20000 then Exit;
  P := 0;
  X := 0;
  Y := 0;
  SX := 0;
  SY := 0;
  for I := 0 to Path.VerbCount - 1 do
    case Path.Verbs[I] of
      pvMove:
        begin
          State.Matrix.Apply(Path.Points[P], Path.Points[P + 1], X, Y);
          SX := X;
          SY := Y;
          Inc(P, 2);
        end;
      pvLine:
        begin
          State.Matrix.Apply(Path.Points[P], Path.Points[P + 1], NX, NY);
          Line;
          X := NX;
          Y := NY;
          Inc(P, 2);
        end;
      pvCurve:
        begin
          State.Matrix.Apply(Path.Points[P + 4], Path.Points[P + 5], X, Y);
          Inc(P, 6);
        end;
      pvClose:
        begin
          NX := SX;
          NY := SY;
          Line;
          X := SX;
          Y := SY;
        end;
    end;
end;

{ TPdfPageText }

constructor TPdfPageText.Create(Store: TPdfStore; Page: TPdfObj);
var
  Reader: TReader;
begin
  inherited Create;
  Reader := TReader.Create(Store);
  try
    Reader.FText := Self;
    try
      Reader.RunPage(Page, UnitMatrix);
    except
      on E: Exception do ;
    end;
    SetLength(Letters, Reader.FCount);
    SetLength(Pictures, Reader.FPictures);
    SetLength(Rules, Reader.FRules);
  finally
    Reader.Free;
  end;
  MakeLines;
end;

function IsWide(const Text: string): Boolean;
var
  P: Integer;
  C: LongWord;
begin
  P := 1;
  if Text = '' then Exit(False);
  C := NextCode(Text, P);
  Result := (C >= $3040) and (C < $3100) or (C >= $3400) and (C < $A000) or
    (C >= $20000) and (C < $30000) or (C >= $3000) and (C < $3040);
end;

function IsEastAsian(const Text: string): Boolean;
var
  P: Integer;
  C: LongWord;
begin
  P := 1;
  if Text = '' then Exit(False);
  C := NextCode(Text, P);
  Result := IsWide(Text) or (C >= $1100) and (C < $1200) or (C >= $3130) and (C < $3190) or
    (C >= $AC00) and (C < $D7A4);
end;

{ Letters that go from right to left }
function IsBackward(const Text: string): Boolean;
var
  P: Integer;
  C: LongWord;
begin
  if Text = '' then Exit(False);
  P := 1;
  C := NextCode(Text, P);
  Result := (C >= $590) and (C < $900) or (C >= $FB1D) and (C < $FE00) or
    (C >= $FE70) and (C < $FEFF);
end;

{ Most files have the letters of Arabic and Hebrew as they are seen from left to right. }
procedure TPdfPageText.TurnBackward;
var
  I, From, Till, K: Integer;
  L: TPdfLetter;
begin
  I := 0;
  while I <= High(Letters) do
  begin
    if not IsBackward(Letters[I].Text) then
    begin
      Inc(I);
      Continue;
    end;
    From := I;
    Till := I;
    while (I < High(Letters)) and (Letters[I + 1].Line = Letters[From].Line) and
      (IsBackward(Letters[I + 1].Text) or (Trim(Letters[I + 1].Text) = '')) do
    begin
      Inc(I);
      if IsBackward(Letters[I].Text) then
        Till := I;
    end;
    I := Till + 1;
    with Letters[Till].Matrix do
      if (E - Letters[From].Matrix.E) * A + (F - Letters[From].Matrix.F) * B <= 0 then Continue;
    for K := 0 to (Till - From - 1) div 2 do
    begin
      L := Letters[From + K];
      Letters[From + K] := Letters[Till - K];
      Letters[Till - K] := L;
    end;
  end;
end;

{ Edited lines stand at the end of the contents. They are read where they are on the page. }
procedure TPdfPageText.PutBack;
var
  Order: array of Integer;
  Boxes: array of TPdfQuad;
  I, K, N, At, Best: Integer;
  Old: array of TPdfLetter;
  OldLines: array of TPdfLine;
  HasAny: Boolean;

  function SizeOf_(Line: Integer): Double;
  begin
    Result := Max(Letters[Lines[Line].First].Size, 0.01);
  end;

  { Of the letter that a line begins with, and the end of the last one }
  procedure Measure(Line: Integer);
  var
    A, B: TPdfQuad;
  begin
    A := Letters[Lines[Line].First].Quad;
    B := Letters[Lines[Line].Last].Quad;
    Boxes[Line] := A;
    Boxes[Line].X[1] := B.X[1];
    Boxes[Line].X[2] := B.X[2];
  end;

  { How far line B is below line A when both are in one column. A large number otherwise }
  function Below(A, B: Integer): Double;
  begin
    Result := 1E9;
    if Abs(Letters[Lines[A].First].Matrix.B) + Abs(Letters[Lines[B].First].Matrix.B) > 0.01 then
      Exit;
    if (Boxes[A].X[0] > Boxes[B].X[1]) or (Boxes[B].X[0] > Boxes[A].X[1]) then Exit;
    Result := Letters[Lines[A].First].Matrix.F - Letters[Lines[B].First].Matrix.F;
    if (Result < SizeOf_(B) * 0.5) or (Result > Max(SizeOf_(A), SizeOf_(B)) * 4) then
      Result := 1E9;
  end;

  function OnOneLine(A, B: Integer): Boolean;
  begin
    Result := Abs(Letters[Lines[A].First].Matrix.F - Letters[Lines[B].First].Matrix.F) <
      SizeOf_(B) * 0.3;
  end;

  { Where line Index goes among the first N, or N }
  function PlaceOf(Index: Integer): Integer;
  var
    J: Integer;
    D, Least: Double;
  begin
    Best := -1;
    Least := 1E8;
    for J := 0 to N - 1 do
    begin
      D := Below(Order[J], Index);
      if D < Least then
      begin
        Least := D;
        Best := J;
      end;
    end;
    if Best >= 0 then
    begin
      { Tables may go from cell to cell. Then what is left of it on the same line comes before. }
      Result := Best + 1;
      while (Result < N) and OnOneLine(Order[Result - 1], Order[Result]) and
        (Boxes[Order[Result]].X[0] > Boxes[Order[Result - 1]].X[0]) do
        Inc(Result);
      while (Result < N) and OnOneLine(Order[Result], Index) and
        (Boxes[Order[Result]].X[0] < Boxes[Index].X[0]) do
        Inc(Result);
      Exit;
    end;
    Least := 1E8;
    for J := 0 to N - 1 do
    begin
      D := Below(Index, Order[J]);
      if D < Least then
      begin
        Least := D;
        Best := J;
      end;
    end;
    if Best < 0 then
      Best := N;
    Result := Best;
  end;

begin
  HasAny := False;
  for I := 0 to High(Lines) do
    HasAny := HasAny or Letters[Lines[I].First].IsEdited;
  if not HasAny then Exit;
  SetLength(Boxes, Length(Lines));
  SetLength(Order, Length(Lines));
  N := 0;
  for I := 0 to High(Lines) do
  begin
    Measure(I);
    if Letters[Lines[I].First].IsEdited then Continue;
    Order[N] := I;
    Inc(N);
  end;
  for I := 0 to High(Lines) do
  begin
    if not Letters[Lines[I].First].IsEdited then Continue;
    At := PlaceOf(I);
    for K := N downto At + 1 do
      Order[K] := Order[K - 1];
    Order[At] := I;
    Inc(N);
  end;
  Old := Copy(Letters);
  OldLines := Copy(Lines);
  N := 0;
  for I := 0 to High(Order) do
  begin
    Lines[I].First := N;
    for K := OldLines[Order[I]].First to OldLines[Order[I]].Last do
    begin
      Letters[N] := Old[K];
      Letters[N].Line := I;
      Inc(N);
    end;
    Lines[I].Last := N - 1;
  end;
end;

procedure TPdfPageText.MakeLines;
var
  Old: array of TPdfLetter;
  I, N, Count: Integer;
  L, Before: ^TPdfLetter;
  Along, Across, Size, AX, AY, Len, EndX, EndY, Gap: Double;
  IsNew: Boolean;
  Space: TPdfLetter;
  Q: TPdfQuad;
begin
  Old := Copy(Letters);
  SetLength(Letters, Length(Old) * 2);
  N := 0;
  Count := 0;
  for I := 0 to High(Old) do
  begin
    L := @Old[I];
    if (L.Text = '') and (N = 0) then Continue;
    IsNew := N = 0;
    Gap := 0;
    if N > 0 then
    begin
      Before := @Letters[N - 1];
      { How far it is from the end of the one before, along its line and across }
      Size := Max(Before.Size, 0.01);
      if L.IsVertical and Before.IsVertical then
      begin
        Along := Before.Matrix.F - L.Matrix.F - Size;
        Across := L.Matrix.E - Before.Matrix.E;
        IsNew := (Abs(Across) > Size * 0.6) or (Along < -Size * 1.5) or (Along > Size * 2);
        Gap := Along / Size;
      end
      else
      begin
        Len := Sqrt(Sqr(Before.Matrix.A) + Sqr(Before.Matrix.B));
        if Len < 1E-9 then
          Len := 1;
        AX := Before.Matrix.A / Len;
        AY := Before.Matrix.B / Len;
        Before.Matrix.Apply(Before.Width, 0, EndX, EndY);
        Along := (L.Matrix.E - EndX) * AX + (L.Matrix.F - EndY) * AY;
        Across := -(L.Matrix.E - EndX) * AY + (L.Matrix.F - EndY) * AX;
        IsNew := (Abs(Across) > Max(Size, L.Size) * 0.45) or (Along < -Size * 0.8) or
          (Along > Size * 6) or
          (AX * L.Matrix.A + AY * L.Matrix.B < 0.7 * Sqrt(Sqr(L.Matrix.A) + Sqr(L.Matrix.B))) or
          (Before.IsVertical <> L.IsVertical);
        Gap := Along / Size;
      end;
      if not IsNew and (Trim(L.Text) <> '') and (Trim(Before.Text) <> '') and
        (Gap > 0.17 + 0.25 * Ord(IsWide(L.Text) and IsWide(Before.Text)) +
        { Some programs put a little room between scripts. }
        0.11 * Ord(IsEastAsian(L.Text) <> IsEastAsian(Before.Text))) then
      begin
        Space := Before^;
        Before.Matrix.Apply(Before.Width, 0, Space.Matrix.E, Space.Matrix.F);
        Space.Text := ' ';
        Space.IsMade := True;
        Space.Width := Along / Max(Len, 1E-9);
        if L.IsVertical then
          Space.Width := 0;
        Space.OpFrom := -1;
        Letters[N] := Space;
        Letters[N].Line := Count - 1;
        Inc(N);
      end;
    end;
    if IsNew then
    begin
      if Count = Length(Lines) then
        SetLength(Lines, Count * 2 + 32);
      Lines[Count] := Default(TPdfLine);
      Lines[Count].First := N;
      Inc(Count);
    end;
    Letters[N] := L^;
    Letters[N].Line := Count - 1;
    Lines[Count - 1].Last := N;
    Inc(N);
  end;
  SetLength(Letters, N);
  SetLength(Lines, Count);
  PutBack;
  TurnBackward;
  for I := 0 to N - 1 do
    with Lines[Letters[I].Line] do
    begin
      Q := Letters[I].Quad;
      if I = First then
      begin
        X1 := Q.Left;
        X2 := Q.Right;
        Y1 := Q.Bottom;
        Y2 := Q.Top;
      end
      else
      begin
        X1 := Min(X1, Q.Left);
        X2 := Max(X2, Q.Right);
        Y1 := Min(Y1, Q.Bottom);
        Y2 := Max(Y2, Q.Top);
      end;
      Size := Size + Letters[I].Size / (Last - First + 1);
    end;
end;

function TPdfPageText.TextOf(First, Last: Integer): string;
var
  I: Integer;
  B: TStringBuilder;
begin
  B := TStringBuilder.Create;
  try
    for I := Max(First, 0) to Min(Last, High(Letters)) do
    begin
      if (I > First) and (Letters[I].Line <> Letters[I - 1].Line) then
        B.Append(#10);
      B.Append(Letters[I].Text);
    end;
    Result := B.ToString;
  finally
    B.Free;
  end;
end;

function TPdfPageText.LineText(Line: Integer): string;
begin
  Result := TextOf(Lines[Line].First, Lines[Line].Last);
end;

function TPdfPageText.LetterAt(X, Y: Double; IsNear: Boolean): Integer;
var
  I, K, Line: Integer;
  D, Best, DX, DY: Double;
  Q: TPdfQuad;
begin
  Result := -1;
  for I := 0 to High(Lines) do
    if (X >= Lines[I].X1 - 1) and (X <= Lines[I].X2 + 1) and (Y >= Lines[I].Y1 - 1) and
      (Y <= Lines[I].Y2 + 1) then
      for K := Lines[I].First to Lines[I].Last do
        if Letters[K].Quad.Holds(X, Y) then
          if (Result < 0) or (Letters[K].Size < Letters[Result].Size) then
            Result := K;
  if (Result >= 0) or not IsNear then Exit;
  { The nearest line first, with more weight for being above or below }
  Line := -1;
  Best := 1E30;
  for I := 0 to High(Lines) do
  begin
    DX := Max(0, Max(Lines[I].X1 - X, X - Lines[I].X2));
    DY := Max(0, Max(Lines[I].Y1 - Y, Y - Lines[I].Y2));
    D := DX + DY * 3;
    if D < Best then
    begin
      Best := D;
      Line := I;
    end;
  end;
  if Line < 0 then Exit;
  Best := 1E30;
  for K := Lines[Line].First to Lines[Line].Last do
  begin
    Q := Letters[K].Quad;
    D := Max(0, Max(Q.Left - X, X - Q.Right)) + Max(0, Max(Q.Bottom - Y, Y - Q.Top));
    if D < Best then
    begin
      Best := D;
      Result := K;
    end;
  end;
end;

function TPdfPageText.PlaceAt(X, Y: Double): Integer;
var
  I: Integer;
  Back: TPdfMatrix;
  PX, PY: Double;
begin
  I := LetterAt(X, Y, True);
  Result := Max(I, 0);
  if I < 0 then Exit;
  if Abs(Letters[I].Matrix.Det) < 1E-12 then Exit;
  Back := Letters[I].Matrix.Inverse;
  Back.Apply(X, Y, PX, PY);
  if Letters[I].IsVertical then
  begin
    if PY < 0.38 then
      Result := I + 1;
  end
  else if PX > Letters[I].Width / 2 then
    Result := I + 1;
end;

function TPdfPageText.Quads(First, Last: Integer): TPdfQuads;
var
  I, K, N: Integer;
  Base, Back: TPdfMatrix;
  X1, Y1, X2, Y2, X, Y: Double;
  Q: TPdfQuad;
begin
  Result := nil;
  First := Max(First, 0);
  Last := Min(Last, High(Letters));
  I := First;
  while I <= Last do
  begin
    { As the first letter stands }
    Base := Letters[I].Matrix;
    if Abs(Base.Det) < 1E-12 then
    begin
      Inc(I);
      Continue;
    end;
    Back := Base.Inverse;
    X1 := 1E30;
    Y1 := 1E30;
    X2 := -1E30;
    Y2 := -1E30;
    N := Letters[I].Line;
    while (I <= Last) and (Letters[I].Line = N) do
    begin
      Q := Letters[I].Quad;
      for K := 0 to 3 do
      begin
        Back.Apply(Q.X[K], Q.Y[K], X, Y);
        X1 := Min(X1, X);
        X2 := Max(X2, X);
        Y1 := Min(Y1, Y);
        Y2 := Max(Y2, Y);
      end;
      Inc(I);
    end;
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := UnitQuad(Base, X1, Y1, X2, Y2);
  end;
end;

{ Letters and digits of all scripts }
function IsWordText(const Text: string): Boolean;
var
  P: Integer;
  C: LongWord;
begin
  if Text = '' then Exit(True);
  P := 1;
  C := NextCode(Text, P);
  if C < 128 then
    Result := AnsiChar(C) in ['0'..'9', 'A'..'Z', 'a'..'z', '_', '''']
  else
    Result := not ((C >= $2000) and (C < $2070) or (C >= $3000) and (C < $3021) or (C = $A0) or
      (C >= $FF00) and (C < $FF10) or (C = $B7) or (C = $AB) or (C = $BB));
end;

procedure TPdfPageText.WordAt(Index: Integer; out First, Last: Integer);
begin
  First := Index;
  Last := Index;
  if (Index < 0) or (Index > High(Letters)) or not IsWordText(Letters[Index].Text) then Exit;
  while (First > 0) and (Letters[First - 1].Line = Letters[Index].Line) and
    IsWordText(Letters[First - 1].Text) do
    Dec(First);
  while (Last < High(Letters)) and (Letters[Last + 1].Line = Letters[Index].Line) and
    IsWordText(Letters[Last + 1].Text) do
    Inc(Last);
end;

function TPdfPageText.Find(const What: string; MatchCase, WholeWords: Boolean): TArray<TPdfFound>;
var
  Chars, Sought: UnicodeString;
  Owner: array of Integer;
  I, K, N, At: Integer;
  S: UnicodeString;
  Found: TPdfFound;

  procedure Put(C: WideChar; Index: Integer);
  begin
    if (C = ' ') and ((N = 0) or (Chars[N] = ' ')) then Exit;
    Inc(N);
    if N > Length(Chars) then
    begin
      SetLength(Chars, N * 2 + 64);
      SetLength(Owner, N * 2 + 65);
    end;
    Chars[N] := C;
    Owner[N] := Index;
  end;

  function Prepared(const Text: string): UnicodeString;
  begin
    Result := UTF8Decode(Text);
    if not MatchCase then
      Result := UnicodeLowerCase(Result);
  end;

  function IsEdge(Position: Integer): Boolean;
  begin
    Result := (Position < 1) or (Position > N) or
      not IsWordText(UTF8Encode(UnicodeString(Chars[Position])));
  end;

begin
  Result := nil;
  N := 0;
  for I := 0 to High(Letters) do
  begin
    if (I > 0) and (Letters[I].Line <> Letters[I - 1].Line) and not IsWide(Letters[I].Text) then
      Put(' ', I - 1);
    S := Prepared(Letters[I].Text);
    for K := 1 to Length(S) do
      if (S[K] = #$A0) or (S[K] < ' ') then
        Put(' ', I)
      else
        Put(S[K], I);
  end;
  SetLength(Chars, N);
  S := Prepared(What);
  Sought := '';
  for K := 1 to Length(S) do
    if (S[K] > ' ') and (S[K] <> #$A0) then
      Sought := Sought + S[K]
    else if (Sought <> '') and (Sought[Length(Sought)] <> ' ') then
      Sought := Sought + ' ';
  if Sought = '' then Exit;
  At := Pos(Sought, Chars);
  while At > 0 do
  begin
    if not WholeWords or IsEdge(At - 1) and IsEdge(At + Length(Sought)) then
    begin
      Found.First := Owner[At];
      Found.Last := Owner[At + Length(Sought) - 1];
      SetLength(Result, Length(Result) + 1);
      Result[High(Result)] := Found;
    end;
    At := Pos(Sought, Chars, At + Length(Sought));
  end;
end;

end.
