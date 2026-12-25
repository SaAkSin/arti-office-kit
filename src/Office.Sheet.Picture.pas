{ What a sheet looks like: where its rows and columns are, and drawing the part that is seen.

  Places are measured in pixels at the real size, where a point is 4/3 of a pixel and a letter
  7 pixels wide, and enlarged afterwards. Rows and columns that stay in place are drawn over the
  ones that move below them. }
unit Office.Sheet.Picture;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Types, Vcl.Backend, Vcl.Graphics, Vcl.VectorGraphics, Office.Sheet.Types,
  Office.Sheet.Refs, Office.Sheet.Styles, Office.Sheet.Model, Office.Sheet.NumberFormat,
  Office.Sheet.Document;

const
  SheetHeaderHeight = 24;
  { The place of an edge that is hidden below the rows or columns that stay }
  HiddenEdge = -100000;

type
  TSheetFrame = record
    Area: TCellArea;
    Color: TColor;
    Dashed: Boolean;
  end;

  { How wide a text is that was drawn before }
  TKnownWidth = record
    Text, FontName: string;
    Size, Wide: Double;
    Bold, Italic: Boolean;
  end;

  TSheetPicture = class
  private
    FColumnAt, FRowAt: array of Integer;
    FColumnSize, FRowSize: Integer;
    FDocument: TSheetDocument;
    FHeaderWidth: Integer;
    { The widths that the heights of wrapped rows were worked out for, for each sheet }
    FMeasured: TStringList;
    { What a style needs to be drawn: 1 for a filling, 2 for lines, 4 when it wraps }
    FNeeds: array of Byte;
    FScale: Double;
    FWidths: array[0..4095] of TKnownWidth;
    FSheet: TSheet;
    FSheetIndex: Integer;
    FFont: TFont;
    { How far the part that is being drawn is moved }
    FPartX, FPartY: Integer;
    { Cells in that part, also those that begin in another one }
    function PartRect(const Area: TCellArea): TRect;
    function FittedHeight(Row: Integer): Double;
    function FontPixels(const Look: TCellLook): Double;
    function InkOf(const Color: TSheetColor; Default: TColor): TColor;
    function FillOf(const Look: TCellLook): TColor;
    function Needs(Style: Integer): Byte;
    function PlaceIn(const Places: array of Integer; Size, Position, Limit: Integer): Integer;
    procedure DrawHeaders(Canvas: TVectorCanvas; Context: TGraphicsContext);
    procedure DrawPane(Canvas: TVectorCanvas; Context: TGraphicsContext; const Part: TCellArea;
      const Box: TRect);
    procedure DrawCell(Canvas: TVectorCanvas; Context: TGraphicsContext; Row, Column: Integer;
      const Part, Merge: TCellArea; const Box: TRect);
    procedure DrawLines(Canvas: TVectorCanvas; const Look: TCellLook; Left, Top, Right,
      Bottom: Integer; Sides: Integer);
    procedure DrawFrame(Canvas: TVectorCanvas; const Area: TCellArea; Color: TColor;
      Wide: Integer; Dashed: Boolean);
    procedure SetScale(Value: Double);
    procedure SetSheetIndex(Value: Integer);
  public
    { In pixels of the screen }
    Width, Height: Integer;
    { How far the rows and columns are moved, at the real size }
    ScrollX, ScrollY: Integer;
    { What is selected. The last area is the one that keys change. }
    Areas: TCellAreas;
    Row, Column: Integer;
    { Frames around what was copied, and around what a formula reads }
    Frames: array of TSheetFrame;
    { The area that the fill handle is dragged to }
    Filling: Boolean;
    FillArea: TCellArea;
    { The cell that is being typed into is not drawn }
    Editing: Boolean;
    constructor Create(ADocument: TSheetDocument; AFont: TFont);
    destructor Destroy; override;
    { Works out all places again }
    procedure Measure;
    { Makes room for the numbers of the rows that are seen }
    procedure Arrange;
    procedure Draw(Canvas: TVectorCanvas; Context: TGraphicsContext);
    { The place where a row begins, without scrolling }
    function RowTop(ARow: Integer): Integer;
    function ColumnLeft(AColumn: Integer): Integer;
    { The upper edge of a row on the control, or HiddenEdge }
    function EdgeY(ARow: Integer): Integer;
    function EdgeX(AColumn: Integer): Integer;
    function RowAt(Y: Integer): Integer;
    function ColumnAt(X: Integer): Integer;
    { Where the rows and columns that stay end on the control }
    function FrozenBottom: Integer;
    function FrozenRight: Integer;
    { The cell with everything that is merged with it, on the control }
    function CellRect(ARow, AColumn: Integer): TRect;
    { The cells that belong together }
    function WholeCell(ARow, AColumn: Integer): TCellArea;
    { The small square at the corner of the selection, or an empty one }
    function HandleRect: TRect;
    { The width in letters that the texts of a column need, or below 0 for an empty one }
    function FittingWidth(AColumn: Integer): Double;
    function IsSelected(ARow, AColumn: Integer): Boolean;
    function TextLines(const Text: string; const Look: TCellLook; Room: Double): TTextArray;
    function CellSpec(const Look: TCellLook): TFontSpec;
    property Document: TSheetDocument read FDocument;
    property HeaderWidth: Integer read FHeaderWidth;
    property Scale: Double read FScale write SetScale;
    property Sheet: TSheet read FSheet;
    property SheetIndex: Integer read FSheetIndex write SetSheetIndex;
  end;

{ The letters of a width as pixels at the real size, as Excel rounds them }
function LettersToPixels(Letters: Double): Integer;
function PixelsToLetters(Pixels: Integer): Double;

implementation

uses
  Math, StrUtils, Office.Ui;

const
  GridColor = TColor($DDD9D5);
  FrozenColor = TColor($A8A29D);
  { The gap between a text and the sides of its cell }
  CellEdge = 3;
  LineFactor = 1.3;
  NeedsFill = 1;
  NeedsLines = 2;
  NeedsWrap = 4;

function LettersToPixels(Letters: Double): Integer;
begin
  Result := Trunc((256 * Letters + 18) / 256 * 7);
end;

function PixelsToLetters(Pixels: Integer): Double;
begin
  Result := Round(Pixels / 7 * 1000) / 1000;
end;

function ToColor(Rgb: LongWord): TColor;
begin
  Result := TColor(((Rgb and $FF) shl 16) or (Rgb and $FF00) or ((Rgb shr 16) and $FF));
end;

{ TSheetPicture }

constructor TSheetPicture.Create(ADocument: TSheetDocument; AFont: TFont);
begin
  inherited Create;
  FDocument := ADocument;
  FFont := AFont;
  FScale := 1;
  FMeasured := TStringList.Create;
  SetLength(Areas, 1);
  Areas[0] := CellArea(0, 0, 0, 0);
  FSheetIndex := -1;
  SetSheetIndex(EnsureRange(ADocument.Active, 0, ADocument.SheetCount - 1));
end;

destructor TSheetPicture.Destroy;
begin
  FMeasured.Free;
  inherited Destroy;
end;

procedure TSheetPicture.SetSheetIndex(Value: Integer);
begin
  FSheetIndex := Value;
  Measure;
end;

procedure TSheetPicture.SetScale(Value: Double);
begin
  FScale := Value;
end;

{ Places }

procedure TSheetPicture.Measure;
var
  I, At, Count: Integer;
  Known, Widths: string;
  Size: Double;
begin
  FSheet := FDocument[FSheetIndex];
  FColumnSize := LettersToPixels(FSheet.State.DefaultWidth);
  FRowSize := Round(FSheet.State.DefaultHeight * 4 / 3);
  Count := Length(FSheet.State.Columns);
  SetLength(FColumnAt, Count + 1);
  At := 0;
  Widths := '';
  for I := 0 to Count - 1 do
  begin
    FColumnAt[I] := At;
    if not FSheet.State.Columns[I].Hidden then
      Inc(At, LettersToPixels(FSheet.ColumnWidth(I)));
    Widths := Widths + IntToStr(At) + ' ';
  end;
  FColumnAt[Count] := At;

  { A text that is wrapped needs other heights when the columns have other widths. }
  Known := FSheet.State.Part;
  if FMeasured.Values[Known] <> Widths then
  begin
    if FMeasured.IndexOfName(Known) >= 0 then
      for I := 0 to High(FSheet.State.Rows) do
        FSheet.State.Rows[I].Fitted := 0;
    FMeasured.Values[Known] := Widths;
  end;
  Count := Length(FSheet.State.Rows);
  SetLength(FRowAt, Count + 1);
  At := 0;
  for I := 0 to Count - 1 do
  begin
    FRowAt[I] := At;
    if FSheet.State.Rows[I].Hidden then
      Continue;
    Size := FSheet.State.Rows[I].Height;
    if Size < 0 then
    begin
      if FSheet.State.Rows[I].Fitted <= 0 then
        FSheet.State.Rows[I].Fitted := FittedHeight(I);
      Size := FSheet.State.Rows[I].Fitted;
    end;
    Inc(At, Round(Size * 4 / 3));
  end;
  FRowAt[Count] := At;
  Arrange;
end;

procedure TSheetPicture.Arrange;
begin
  FHeaderWidth := Max(40, 8 * Length(IntToStr(RowAt(Height) + 1)) + 14);
end;

function TSheetPicture.FontPixels(const Look: TCellLook): Double;
begin
  Result := Look.FontSize * 4 / 3;
end;

function TSheetPicture.Needs(Style: Integer): Byte;
var
  Look: TCellLook;
  Edge: TSheetEdge;
  I: Integer;
begin
  if Style >= Length(FNeeds) then
  begin
    I := Length(FNeeds);
    SetLength(FNeeds, Max(FDocument.Styles.Count, Style + 1));
    for I := I to High(FNeeds) do
      FNeeds[I] := 255;
  end;
  if FNeeds[Style] = 255 then
  begin
    Look := FDocument.Styles.Look(Style);
    Result := 0;
    if Look.Fill.Kind <> ckNone then
      Result := Result or NeedsFill;
    for Edge := Low(TSheetEdge) to High(TSheetEdge) do
      if Look.Lines[Edge].Style <> '' then
        Result := Result or NeedsLines;
    { Together with letters that do not fit into the usual row }
    if Look.Wrap or (Look.FontSize > 11) then
      Result := Result or NeedsWrap;
    FNeeds[Style] := Result;
  end;
  Result := FNeeds[Style];
end;

{ The height in points that the letters of a row ask for }
function TSheetPicture.FittedHeight(Row: Integer): Double;
var
  I, Lines, Room: Integer;
  Look: TCellLook;
  Merge: TCellArea;
  Text: string;
begin
  Result := FSheet.State.DefaultHeight;
  with FSheet.State.Rows[Row] do
    for I := 0 to High(Cells) do
    begin
      if Needs(Cells[I].Style) and NeedsWrap = 0 then
        Continue;
      Look := FDocument.Styles.Look(Cells[I].Style);
      Lines := 1;
      if Look.Wrap and (Cells[I].Value.Kind = Office.Sheet.Types.vkText) and
        not FSheet.MergeAt(Row, Cells[I].Column, Merge) then
      begin
        Room := ColumnLeft(Cells[I].Column + 1) - ColumnLeft(Cells[I].Column) - 2 * CellEdge;
        Text := FDocument.ShownText(FSheetIndex, Row, Cells[I].Column);
        if Room > 0 then
          Lines := Max(1, Length(TextLines(Text, Look, Room)));
      end;
      Result := Max(Result, Ceil(Lines * FontPixels(Look) * LineFactor + 1) * 3 / 4);
    end;
  { The largest height that a row can have }
  Result := Min(Result, 409.5);
end;

function TSheetPicture.RowTop(ARow: Integer): Integer;
begin
  if ARow <= High(FRowAt) then
    Result := FRowAt[ARow]
  else
    Result := FRowAt[High(FRowAt)] + (ARow - High(FRowAt)) * FRowSize;
end;

function TSheetPicture.ColumnLeft(AColumn: Integer): Integer;
begin
  if AColumn <= High(FColumnAt) then
    Result := FColumnAt[AColumn]
  else
    Result := FColumnAt[High(FColumnAt)] + (AColumn - High(FColumnAt)) * FColumnSize;
end;

{ The last line that begins at the position or before it, and is not hidden }
function TSheetPicture.PlaceIn(const Places: array of Integer; Size, Position,
  Limit: Integer): Integer;
var
  Low, High, Middle: Integer;
begin
  Position := Max(0, Position);
  High := Length(Places) - 1;
  if Position >= Places[High] then
    Exit(Min(Limit - 1, High + (Position - Places[High]) div Max(1, Size)));
  Low := 0;
  while High - Low > 1 do
  begin
    Middle := (Low + High) div 2;
    if Places[Middle] <= Position then
      Low := Middle
    else
      High := Middle;
  end;
  Result := Low;
end;

function TSheetPicture.FrozenBottom: Integer;
begin
  Result := SheetHeaderHeight + Round(RowTop(FSheet.State.FrozenRows) * FScale);
end;

function TSheetPicture.FrozenRight: Integer;
begin
  Result := FHeaderWidth + Round(ColumnLeft(FSheet.State.FrozenColumns) * FScale);
end;

function TSheetPicture.EdgeY(ARow: Integer): Integer;
begin
  if ARow <= FSheet.State.FrozenRows then
    Exit(SheetHeaderHeight + Round(RowTop(ARow) * FScale));
  Result := SheetHeaderHeight + Round((RowTop(ARow) - ScrollY) * FScale);
  if Result < FrozenBottom then
    Result := HiddenEdge;
end;

function TSheetPicture.EdgeX(AColumn: Integer): Integer;
begin
  if AColumn <= FSheet.State.FrozenColumns then
    Exit(FHeaderWidth + Round(ColumnLeft(AColumn) * FScale));
  Result := FHeaderWidth + Round((ColumnLeft(AColumn) - ScrollX) * FScale);
  if Result < FrozenRight then
    Result := HiddenEdge;
end;

function TSheetPicture.RowAt(Y: Integer): Integer;
var
  Position: Integer;
begin
  Position := Floor((Y - SheetHeaderHeight) / FScale);
  if Y >= FrozenBottom then
    Inc(Position, ScrollY);
  Result := PlaceIn(FRowAt, FRowSize, Position, MaxSheetRows);
end;

function TSheetPicture.ColumnAt(X: Integer): Integer;
var
  Position: Integer;
begin
  Position := Floor((X - FHeaderWidth) / FScale);
  if X >= FrozenRight then
    Inc(Position, ScrollX);
  Result := PlaceIn(FColumnAt, FColumnSize, Position, MaxSheetColumns);
end;

function TSheetPicture.WholeCell(ARow, AColumn: Integer): TCellArea;
begin
  if not FSheet.MergeAt(ARow, AColumn, Result) then
    Result := CellArea(ARow, AColumn, ARow, AColumn);
end;

function TSheetPicture.CellRect(ARow, AColumn: Integer): TRect;
var
  Area: TCellArea;

  { Without the rule for hidden edges, so that a cell that is partly hidden has a size }
  function Place(Position, Frozen, Start, Shift, Index: Integer): Integer;
  begin
    if Index < Frozen then
      Shift := 0;
    Result := Start + Round((Position - Shift) * FScale);
  end;

begin
  Area := WholeCell(ARow, AColumn);
  Result.Left := Place(ColumnLeft(Area.Column), FSheet.State.FrozenColumns, FHeaderWidth, ScrollX,
    Area.Column);
  Result.Right := Place(ColumnLeft(Area.LastColumn + 1), FSheet.State.FrozenColumns, FHeaderWidth,
    ScrollX, Area.LastColumn);
  Result.Top := Place(RowTop(Area.Row), FSheet.State.FrozenRows, SheetHeaderHeight, ScrollY,
    Area.Row);
  Result.Bottom := Place(RowTop(Area.LastRow + 1), FSheet.State.FrozenRows, SheetHeaderHeight,
    ScrollY, Area.LastRow);
end;

function TSheetPicture.HandleRect: TRect;
var
  X, Y: Integer;
begin
  Result := Rect(0, 0, 0, 0);
  if (Length(Areas) <> 1) or Editing then
    Exit;
  X := EdgeX(Areas[0].LastColumn + 1);
  Y := EdgeY(Areas[0].LastRow + 1);
  { A whole row has it at its beginning, and a whole column at its top. }
  if Areas[0].LastColumn = MaxSheetColumns - 1 then
    X := FHeaderWidth + 3;
  if Areas[0].LastRow = MaxSheetRows - 1 then
    Y := SheetHeaderHeight + 3;
  if (X = HiddenEdge) or (Y = HiddenEdge) then
    Exit;
  Result := Rect(X - 4, Y - 4, X + 3, Y + 3);
end;

function TSheetPicture.IsSelected(ARow, AColumn: Integer): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Areas) do
    if Areas[I].Contains(ARow, AColumn) then
      Exit(True);
  Result := False;
end;

{ Texts }

function TSheetPicture.CellSpec(const Look: TCellLook): TFontSpec;
begin
  Result.Name := Look.FontName;
  Result.Height := -Max(1, Round(FontPixels(Look)));
  Result.Color := clBlack;
  Result.Style := [];
  if Look.Bold then
    Include(Result.Style, fsBold);
  if Look.Italic then
    Include(Result.Style, fsItalic);
end;

{ Breaks a text at blanks, and within a word that is wider than the cell. Room is measured at
  the real size. }
function TSheetPicture.TextLines(const Text: string; const Look: TCellLook;
  Room: Double): TTextArray;
var
  Spec: TFontSpec;
  Size: Double;
  Line, Word: string;
  At, Start: Integer;

  function Fits(const Part: string): Boolean;
  begin
    Result := Backend.MeasureTextAt(TrimRight(Part), Spec, Size) <= Room;
  end;

  procedure Finish;
  begin
    SetLength(Result, Length(Result) + 1);
    Result[High(Result)] := TrimRight(Line);
    Line := '';
  end;

  { As much of the word as fits, but one letter at least }
  procedure Cut;
  var
    Low, High, Middle: Integer;
  begin
    while not Fits(Word) do
    begin
      Low := 1;
      High := Length(Word);
      while Low < High do
      begin
        Middle := (Low + High + 1) div 2;
        if Fits(Copy(Word, 1, Middle)) then
          Low := Middle
        else
          High := Middle - 1;
      end;
      { Not within a letter }
      while (Low > 0) and (Low < Length(Word)) and (Ord(Word[Low + 1]) and $C0 = $80) do
        Dec(Low);
      if Low = 0 then
      begin
        Low := 1;
        while (Low < Length(Word)) and (Ord(Word[Low + 1]) and $C0 = $80) do
          Inc(Low);
      end;
      if Low >= Length(Word) then
        Break;
      Line := Copy(Word, 1, Low);
      Finish;
      Delete(Word, 1, Low);
    end;
  end;

begin
  Result := nil;
  Spec := CellSpec(Look);
  Size := FontPixels(Look);
  Line := '';
  At := 1;
  while At <= Length(Text) do
  begin
    if Text[At] in [#10, #13] then
    begin
      if (Text[At] = #13) and (At < Length(Text)) and (Text[At + 1] = #10) then
        Inc(At);
      Finish;
      Inc(At);
      Continue;
    end;
    Start := At;
    while (At <= Length(Text)) and not (Text[At] in [' ', #9, #10, #13]) do
      Inc(At);
    while (At <= Length(Text)) and (Text[At] in [' ', #9]) do
      Inc(At);
    Word := Copy(Text, Start, At - Start);
    if (Line <> '') and not Fits(Line + Word) then
      Finish;
    if Line = '' then
      Cut;
    Line := Line + Word;
  end;
  if (Line <> '') or (Result = nil) or ((Text <> '') and (Text[Length(Text)] = #10)) then
    Finish;
end;

function TSheetPicture.FittingWidth(AColumn: Integer): Double;
var
  I, Rows: Integer;
  Cell: PSheetCell;
  Look: TCellLook;
  Merge: TCellArea;
  Wide: Double;
  Line: string;
begin
  Wide := 0;
  { Enough for what people look at, and still quick }
  Rows := Min(Length(FSheet.State.Rows), 20000);
  for I := 0 to Rows - 1 do
  begin
    Cell := FSheet.Find(I, AColumn);
    if (Cell = nil) or (Cell.Value.Kind = vkEmpty) or FSheet.RowIsHidden(I) or
      FSheet.MergeAt(I, AColumn, Merge) then
      Continue;
    Look := FDocument.Styles.Look(Cell.Style);
    for Line in SplitString(FDocument.ShownText(FSheetIndex, I, AColumn), #10) do
      Wide := Max(Wide, Backend.MeasureTextAt(Line, CellSpec(Look), FontPixels(Look)) +
        9 * Look.Indent);
  end;
  Result := -1;
  if Wide > 0 then
    Result := Min(255, PixelsToLetters(Ceil(Wide) + 2 * CellEdge + 2));
end;

{ Drawing }

function TSheetPicture.InkOf(const Color: TSheetColor; Default: TColor): TColor;
begin
  Result := Default;
  if Color.Kind <> ckNone then
    Result := ToColor(FDocument.Styles.RgbOf(Color, 0));
end;

function TSheetPicture.FillOf(const Look: TCellLook): TColor;
begin
  Result := InkOf(Look.Fill, clWhite);
  if (Look.Pattern <> '') and (Look.Pattern <> 'solid') then
    Result := MixColor(InkOf(Look.PatternBack, clWhite), Result, 0.4);
end;

{ Sides: 1 left, 2 top, 4 right and 8 bottom }
procedure TSheetPicture.DrawLines(Canvas: TVectorCanvas; const Look: TCellLook; Left, Top, Right,
  Bottom: Integer; Sides: Integer);
var
  Path: TVectorPath;

  { A line over or left of Place, which is the first pixel of the next cell }
  procedure Line(const Kind: TSheetLine; Upright: Boolean; Place, First, Last: Integer);
  var
    Ink: TColor;
    Wide, At: Integer;
  begin
    if Kind.Style = '' then
      Exit;
    Ink := InkOf(Kind.Color, clBlack);
    Wide := 1;
    if Copy(Kind.Style, 1, 6) = 'medium' then
      Wide := 2
    else if (Kind.Style = 'thick') or (Kind.Style = 'double') then
      Wide := 3
    else if Kind.Style = 'slantDashDot' then
      Wide := 2;
    At := Place - 1 - Ord(Wide > 1);
    if (Pos('ash', Kind.Style) > 0) or (Kind.Style = 'dotted') or (Kind.Style = 'hair') then
    begin
      Path.Clear;
      if Upright then
      begin
        Path.MoveTo(At + Wide / 2, First);
        Path.LineTo(At + Wide / 2, Last);
      end
      else
      begin
        Path.MoveTo(First, At + Wide / 2);
        Path.LineTo(Last, At + Wide / 2);
      end;
      if Kind.Style = 'hair' then
        Canvas.SetDash([1, 1])
      else if Kind.Style = 'dotted' then
        Canvas.SetDash([2, 2])
      else if Pos('DotDot', Kind.Style) > 0 then
        Canvas.SetDash([8, 3, 2, 3, 2, 3])
      else if Pos('Dot', Kind.Style) > 0 then
        Canvas.SetDash([8, 3, 2, 3])
      else
        Canvas.SetDash([4, 2]);
      Canvas.FillColor := clNone;
      Canvas.StrokeColor := Ink;
      Canvas.StrokeWidth := Wide;
      Canvas.DrawPath(Path);
      Canvas.SetDash([]);
      Exit;
    end;
    if Upright then
    begin
      DrawBox(Canvas, At, First - 1, Wide, Last - First + 1, 0, Ink);
      if Kind.Style = 'double' then
        DrawBox(Canvas, At + 1, First - 1, 1, Last - First + 1, 0, clWhite);
    end
    else
    begin
      DrawBox(Canvas, First - 1, At, Last - First + 1, Wide, 0, Ink);
      if Kind.Style = 'double' then
        DrawBox(Canvas, First - 1, At + 1, Last - First + 1, 1, 0, clWhite);
    end;
  end;

begin
  Path := TVectorPath.Create;
  try
    if Sides and 1 <> 0 then
      Line(Look.Lines[seLeft], True, Left, Top, Bottom);
    if Sides and 2 <> 0 then
      Line(Look.Lines[seTop], False, Top, Left, Right);
    if Sides and 4 <> 0 then
      Line(Look.Lines[seRight], True, Right, Top, Bottom);
    if Sides and 8 <> 0 then
      Line(Look.Lines[seBottom], False, Bottom, Left, Right);
    if (Sides = 15) and (Look.Lines[seDiagonal].Style <> '') then
    begin
      if Look.DiagonalDown then
      begin
        Path.MoveTo(Left, Top);
        Path.LineTo(Right, Bottom);
      end;
      if Look.DiagonalUp then
      begin
        Path.MoveTo(Left, Bottom);
        Path.LineTo(Right, Top);
      end;
      Canvas.FillColor := clNone;
      Canvas.StrokeColor := InkOf(Look.Lines[seDiagonal].Color, clBlack);
      Canvas.StrokeWidth := 1;
      if Path.Count > 0 then
        Canvas.DrawPath(Path);
    end;
  finally
    Path.Free;
  end;
end;

{ The text of a cell. It goes on over empty cells beside it when it is too long. }
function TSheetPicture.PartRect(const Area: TCellArea): TRect;
begin
  Result := Rect(FHeaderWidth + Round((ColumnLeft(Area.Column) - FPartX) * FScale),
    SheetHeaderHeight + Round((RowTop(Area.Row) - FPartY) * FScale),
    FHeaderWidth + Round((ColumnLeft(Area.LastColumn + 1) - FPartX) * FScale),
    SheetHeaderHeight + Round((RowTop(Area.LastRow + 1) - FPartY) * FScale));
end;

procedure TSheetPicture.DrawCell(Canvas: TVectorCanvas; Context: TGraphicsContext; Row,
  Column: Integer; const Part, Merge: TCellArea; const Box: TRect);
var
  Cell: PSheetCell;
  Look: TCellLook;
  Value: TFormattedValue;
  Lines: TTextArray;
  R, Clip: TRect;
  Ink, Ground: TColor;
  Size, Pitch, Wide, X, Y, Room, Indent: Double;
  Align, Text: string;
  I, First, Last, Place, Kept: Integer;
  Cuts: Boolean;

  { Measuring takes long, and the same texts are drawn again whenever the sheet moves. }
  function WidthOf(const Line: string): Double;
  var
    Known: ^TKnownWidth;
    Place, K: Integer;
  begin
    Place := Round(Size * 64) and High(FWidths);
    for K := 1 to Min(Length(Line), 64) do
      Place := (Place * 31 + Ord(Line[K])) and High(FWidths);
    Known := @FWidths[Place];
    if (Known.Text <> Line) or (Known.Size <> Size) or (Known.FontName <> Look.FontName) or
      (Known.Bold <> Look.Bold) or (Known.Italic <> Look.Italic) then
    begin
      Known.Wide := Canvas.TextWidth(Line);
      Known.Text := Line;
      Known.Size := Size;
      Known.FontName := Look.FontName;
      Known.Bold := Look.Bold;
      Known.Italic := Look.Italic;
    end;
    Result := Known.Wide;
  end;

  function IsFree(AColumn: Integer): Boolean;
  var
    Other: PSheetCell;
    Area: TCellArea;
  begin
    if (AColumn < 0) or (AColumn >= MaxSheetColumns) then
      Exit(False);
    Other := FSheet.Find(Row, AColumn);
    Result := ((Other = nil) or (Other.Value.Kind = vkEmpty)) and
      not FSheet.MergeAt(Row, AColumn, Area);
  end;

  { Gives a number fewer digits until it fits }
  function Shorter(Number: Double): string;
  var
    Places: Integer;
  begin
    for Places := 9 downto 0 do
    begin
      Result := GeneralText(StrToFloatDef(FixedText(Number, Places), Number));
      if Pos('E', Result) > 0 then
        Break;
      if Canvas.TextWidth(Result) <= Room then
        Exit;
    end;
    Result := '';
  end;

begin
  Cell := FSheet.Find(Row, Column);
  if (Cell = nil) or (Cell.Value.Kind = vkEmpty) then
    Exit;
  Value := FDocument.Shown(FSheetIndex, Row, Column);
  Text := Value.Text;
  if Text = '' then
    Exit;
  Look := FDocument.Styles.Look(Cell.Style);
  R := PartRect(Merge);
  if (R.Right <= R.Left) or (R.Bottom <= R.Top) then
    Exit;
  Size := FontPixels(Look) * FScale;
  Canvas.Font.Name := Look.FontName;
  Canvas.Font.Style := CellSpec(Look).Style;
  if Look.Underline or Look.DoubleUnderline then
    Canvas.Font.Style := Canvas.Font.Style + [fsUnderline];
  if Look.Strike then
    Canvas.Font.Style := Canvas.Font.Style + [fsStrikeOut];
  if Look.Raised <> 0 then
    Size := Size * 0.65;
  Canvas.FontSize := Size;
  Ink := InkOf(Look.FontColor, clBlack);
  if Value.HasColor then
    Ink := ToColor(Value.Color);
  Canvas.Font.Color := Ink;

  Align := Look.Horizontal;
  if (Align = '') or (Align = 'general') then
    case Cell.Value.Kind of
      Office.Sheet.Types.vkText: Align := 'left';
      Office.Sheet.Types.vkNumber: Align := 'right';
    else
      Align := 'center';
    end;
  Indent := 0;
  if (Align = 'left') or (Align = 'right') then
    Indent := Look.Indent * 9 * FScale;
  Room := R.Right - R.Left - 2 * CellEdge * FScale - Indent;
  Pitch := Size * LineFactor;

  { Upright }
  if (Look.Rotation >= 45) and (Look.Rotation <= 90) or (Look.Rotation >= 135) and
    (Look.Rotation <= 180) then
  begin
    Text := StringReplace(Text, #10, ' ', [rfReplaceAll]);
    Wide := Canvas.TextWidth(Text);
    X := (R.Left + R.Right) / 2 + Size * 0.36;
    if Align = 'left' then
      X := R.Left + CellEdge * FScale + Size
    else if Align = 'right' then
      X := R.Right - (CellEdge + 1) * FScale;
    Y := R.Bottom - CellEdge * FScale;
    if Look.Vertical = 'center' then
      Y := (R.Top + R.Bottom + Wide) / 2
    else if Look.Vertical = 'top' then
      Y := R.Top + CellEdge * FScale + Wide;
    if Context <> nil then
    begin
      Context.SaveState;
      Context.ClipRect(R);
    end;
    Canvas.DrawTextUp(X, Y, Text);
    if Context <> nil then
      Context.RestoreState;
    Exit;
  end;

  Lines := nil;
  if Look.Rotation = 255 then
  begin
    { Letters below each other }
    Align := 'center';
    I := 1;
    while I <= Length(Text) do
    begin
      Place := I;
      Inc(I);
      while (I <= Length(Text)) and (Ord(Text[I]) and $C0 = $80) do
        Inc(I);
      SetLength(Lines, Length(Lines) + 1);
      Lines[High(Lines)] := Copy(Text, Place, I - Place);
    end;
  end
  else if (Look.Wrap or (Align = 'justify') or (Align = 'distributed')) and
    (Cell.Value.Kind = Office.Sheet.Types.vkText) then
    Lines := TextLines(Text, Look, Room / FScale)
  else
  begin
    SetLength(Lines, 1);
    Lines[0] := StringReplace(StringReplace(Text, #13, '', [rfReplaceAll]), #10, '',
      [rfReplaceAll]);
  end;

  Clip := R;
  Dec(Clip.Right);
  Dec(Clip.Bottom);
  First := Column;
  Last := Merge.LastColumn;
  if (Length(Lines) = 1) and not Look.Wrap and (Look.Rotation <> 255) then
  begin
    Wide := WidthOf(Lines[0]);
    if (Wide > Room) and Look.Shrink and (Room > 0) then
    begin
      Size := Size * Room / Wide;
      Canvas.FontSize := Size;
    end
    else if (Wide > Room) and (Cell.Value.Kind = Office.Sheet.Types.vkNumber) then
    begin
      Text := '';
      if SameText(Look.NumberFormat, GeneralFormat) then
        Text := Shorter(Cell.Value.Num);
      if Text = '' then
        Text := DupeString('#', Max(0, Trunc((Room + 2) / Max(1, Canvas.TextWidth('#')))));
      Lines[0] := Text;
      Value.FillAt := 0;
    end
    else if (Wide > Room) and (Cell.Value.Kind = Office.Sheet.Types.vkText) and
      Merge.IsCell and (Align <> 'fill') then
    begin
      { Over the empty cells to the side that the text does not fit at }
      X := Wide - Room;
      if Align = 'center' then
        X := X / 2;
      if Align <> 'right' then
        while (X > 0) and (Last <= Part.LastColumn) and IsFree(Last + 1) do
        begin
          Inc(Last);
          X := X - (ColumnLeft(Last + 1) - ColumnLeft(Last)) * FScale;
        end;
      X := Wide - Room;
      if Align = 'center' then
        X := X / 2;
      if Align <> 'left' then
        while (X > 0) and (First >= Part.Column) and IsFree(First - 1) do
        begin
          Dec(First);
          X := X - (ColumnLeft(First + 1) - ColumnLeft(First)) * FScale;
        end;
      Clip.Left := PartRect(CellArea(Row, First, Row, First)).Left;
      Clip.Right := PartRect(CellArea(Row, Last, Row, Last)).Right - 1;
      { The lines between these cells are not to go through the text. }
      for I := First to Last - 1 do
      begin
        Place := PartRect(CellArea(Row, I, Row, I)).Right;
        if FSheet.State.ShowGrid and
          (Needs(FSheet.StyleAt(Row, I)) and (NeedsFill or NeedsLines) = 0) and
          (Needs(FSheet.StyleAt(Row, I + 1)) and (NeedsFill or NeedsLines) = 0) then
        begin
          Ground := clWhite;
          if IsSelected(Row, I) and IsSelected(Row, I + 1) then
            Ground := MixColor(clWhite, UiAccent, 0.1);
          DrawBox(Canvas, Place - 1, R.Top, 1, R.Bottom - R.Top - 1, 0, Ground);
        end;
      end;
    end;
  end;

  Y := R.Bottom - CellEdge * FScale * 0.7 - Pitch * Length(Lines);
  if Look.Vertical = 'top' then
    Y := R.Top + FScale
  else if (Look.Vertical = 'center') or (Look.Vertical = 'justify') or
    (Look.Vertical = 'distributed') then
    Y := (R.Top + R.Bottom - Pitch * Length(Lines)) / 2;
  { What does not fit is cut off below, so that the beginning can be read. }
  if (Length(Lines) > 1) and (Y < R.Top) then
    Y := R.Top + FScale;
  if Look.Raised < 0 then
    Y := Y + Size * 0.1
  else if Look.Raised > 0 then
    Y := Y - Size * 0.5;

  { Cutting off takes long, so it is only done where a text may reach over an edge. }
  Cuts := (Context <> nil) and ((Length(Lines) > 1) or (Y < Clip.Top) or
    (Y + Pitch * 1.1 > Clip.Bottom) or (WidthOf(Lines[0]) + 2 * CellEdge * FScale + Indent >
    Clip.Right - Clip.Left) or Look.Italic);
  if Cuts then
  begin
    Context.SaveState;
    Context.ClipRect(Clip);
  end;
  for I := 0 to High(Lines) do
  begin
    if Y + I * Pitch > Box.Bottom then
      Break;
    Text := Lines[I];
    { An amount has its sign at one side and the number at the other. }
    if (Value.FillAt > 0) and (Length(Lines) = 1) then
    begin
      Canvas.DrawText(R.Left + CellEdge * FScale, Y + Pitch * 0.78,
        Copy(Text, 1, Value.FillAt - 1));
      Text := Copy(Text, Value.FillAt, MaxInt);
      Align := 'right';
    end;
    Wide := WidthOf(Text);
    X := R.Left + CellEdge * FScale + Indent;
    if Align = 'right' then
      X := R.Right - CellEdge * FScale - Indent - Wide
    else if (Align = 'center') or (Align = 'centerContinuous') then
      X := (R.Left + R.Right - Wide) / 2;
    { A picture in a file cannot be cut off. There the letters that do not fit are left out. }
    if Context = nil then
    begin
      Kept := Length(Text);
      while (Kept > 0) and (X + Canvas.TextWidth(Copy(Text, 1, Kept)) > Clip.Right + 1) do
      begin
        Dec(Kept);
        while (Kept > 0) and (Kept < Length(Text)) and (Ord(Text[Kept + 1]) and $C0 = $80) do
          Dec(Kept);
      end;
      Text := Copy(Text, 1, Kept);
    end;
    Canvas.DrawText(X, Y + I * Pitch + Pitch * 0.78, Text);
  end;
  if Cuts then
    Context.RestoreState;
end;

procedure TSheetPicture.DrawFrame(Canvas: TVectorCanvas; const Area: TCellArea; Color: TColor;
  Wide: Integer; Dashed: Boolean);
var
  Path: TVectorPath;
  Left, Top, Right, Bottom: Integer;
  OutLeft, OutTop, OutRight, OutBottom: Integer;

  { The middle of the line between the cells. At the headers it goes inside, where it is seen. }
  function Middle(Edge, Header: Integer): Double;
  begin
    Result := Edge - 0.5;
    if Edge <= Header then
      Result := Edge + Wide / 2;
  end;

  procedure Side(X1, Y1, X2, Y2: Double);
  begin
    Path.MoveTo(X1, Y1);
    Path.LineTo(X2, Y2);
  end;

begin
  Left := EdgeX(Area.Column);
  Top := EdgeY(Area.Row);
  Right := EdgeX(Area.LastColumn + 1);
  Bottom := EdgeY(Area.LastRow + 1);
  if (Right = HiddenEdge) and (Area.LastColumn >= FSheet.State.FrozenColumns) and
    (Area.Column >= FSheet.State.FrozenColumns) or (Bottom = HiddenEdge) and
    (Area.LastRow >= FSheet.State.FrozenRows) and (Area.Row >= FSheet.State.FrozenRows) then
    Exit;
  { Beyond the sides nothing is drawn, and the numbers stay small. }
  OutLeft := Left;
  if (Left = HiddenEdge) then
    OutLeft := FrozenRight;
  OutTop := Top;
  if Top = HiddenEdge then
    OutTop := FrozenBottom;
  OutRight := Min(Right, Width + 10);
  if Right = HiddenEdge then
    OutRight := FrozenRight;
  OutBottom := Min(Bottom, Height + 10);
  if Bottom = HiddenEdge then
    OutBottom := FrozenBottom;
  if (OutLeft > Width + 10) or (OutTop > Height + 10) then
    Exit;
  Path := TVectorPath.Create;
  try
    if Left <> HiddenEdge then
      Side(Middle(Left, FHeaderWidth), OutTop - 1, Middle(Left, FHeaderWidth), OutBottom);
    if Top <> HiddenEdge then
      Side(OutLeft - 1, Middle(Top, SheetHeaderHeight), OutRight, Middle(Top,
        SheetHeaderHeight));
    if (Right <> HiddenEdge) and (Right <= Width) then
      Side(Right - 0.5, OutTop - 1, Right - 0.5, OutBottom);
    if (Bottom <> HiddenEdge) and (Bottom <= Height) then
      Side(OutLeft - 1, Bottom - 0.5, OutRight, Bottom - 0.5);
    if Path.Count = 0 then
      Exit;
    if Dashed then
      Canvas.SetDash([5, 3]);
    Canvas.FillColor := clNone;
    Canvas.StrokeColor := Color;
    Canvas.StrokeWidth := Wide;
    Canvas.DrawPath(Path);
    Canvas.SetDash([]);
  finally
    Path.Free;
  end;
end;

{ Part is what of the sheet is seen in Box }
procedure TSheetPicture.DrawPane(Canvas: TVectorCanvas; Context: TGraphicsContext;
  const Part: TCellArea; const Box: TRect);
var
  Merges: TCellAreas;
  Merge: TCellArea;
  Look: TCellLook;
  Ys, Xs: array of Integer;
  I, J, X, Y, First, Last, Style, Sides: Integer;
  Ground: TColor;
  R: TRect;
  Handle: TRect;

  function MergeOf(ARow, AColumn: Integer; out Area: TCellArea): Boolean;
  var
    K: Integer;
  begin
    for K := 0 to High(Merges) do
      if Merges[K].Contains(ARow, AColumn) then
      begin
        Area := Merges[K];
        Exit(True);
      end;
    Area := CellArea(ARow, AColumn, ARow, AColumn);
    Result := False;
  end;

  function Tint(Color: TColor; ARow, AColumn: Integer): TColor;
  begin
    Result := Color;
    if IsSelected(ARow, AColumn) and not ((ARow = Row) and (AColumn = Column)) then
      Result := MixColor(Color, UiAccent, 0.1);
  end;

  procedure Mark(const Area: TCellArea; Color: TColor);
  var
    L, T, W, H: Integer;
  begin
    if not Area.Overlaps(Part) then
      Exit;
    L := Xs[Max(Area.Column, Part.Column) - Part.Column];
    T := Ys[Max(Area.Row, Part.Row) - Part.Row];
    W := Xs[Min(Area.LastColumn, Part.LastColumn) - Part.Column + 1] - L;
    H := Ys[Min(Area.LastRow, Part.LastRow) - Part.Row + 1] - T;
    if (W > 0) and (H > 0) then
      DrawBox(Canvas, L, T, W, H, 0, Color);
  end;

begin
  if (Box.Right <= Box.Left) or (Box.Bottom <= Box.Top) then
    Exit;
  if Context <> nil then
  begin
    Context.SaveState;
    Context.ClipRect(Box);
  end;
  { The edges of the cells, which may begin outside }
  SetLength(Xs, Part.LastColumn - Part.Column + 2);
  X := ScrollX;
  if Part.Column < FSheet.State.FrozenColumns then
    X := 0;
  FPartX := X;
  for I := 0 to High(Xs) do
    Xs[I] := FHeaderWidth + Round((ColumnLeft(Part.Column + I) - X) * FScale);
  SetLength(Ys, Part.LastRow - Part.Row + 2);
  Y := ScrollY;
  if Part.Row < FSheet.State.FrozenRows then
    Y := 0;
  FPartY := Y;
  for I := 0 to High(Ys) do
    Ys[I] := SheetHeaderHeight + Round((RowTop(Part.Row + I) - Y) * FScale);

  DrawBox(Canvas, Box.Left, Box.Top, Box.Right - Box.Left, Box.Bottom - Box.Top, 0, clWhite);
  for I := 0 to High(Areas) do
    Mark(Areas[I], MixColor(clWhite, UiAccent, 0.1));
  Merge := WholeCell(Row, Column);
  Mark(Merge, clWhite);
  if FSheet.State.ShowGrid then
  begin
    for I := 1 to High(Xs) do
      if Xs[I] > Xs[I - 1] then
        DrawBox(Canvas, Xs[I] - 1, Box.Top, 1, Ys[High(Ys)] - Box.Top, 0, GridColor);
    for I := 1 to High(Ys) do
      if Ys[I] > Ys[I - 1] then
        DrawBox(Canvas, Box.Left, Ys[I] - 1, Xs[High(Xs)] - Box.Left, 1, 0, GridColor);
  end;

  Merges := nil;
  for I := 0 to High(FSheet.State.Merges) do
    if FSheet.State.Merges[I].Overlaps(Part) then
    begin
      SetLength(Merges, Length(Merges) + 1);
      Merges[High(Merges)] := FSheet.State.Merges[I];
    end;
  { Fillings also cover the lines around the cell. }
  for I := Part.Row to Part.LastRow do
    if Ys[I - Part.Row + 1] > Ys[I - Part.Row] then
      for J := Part.Column to Part.LastColumn do
      begin
        if Xs[J - Part.Column + 1] <= Xs[J - Part.Column] then
          Continue;
        Style := FSheet.StyleAt(I, J);
        if (Needs(Style) and NeedsFill = 0) or MergeOf(I, J, Merge) then
          Continue;
        Ground := Tint(FillOf(FDocument.Styles.Look(Style)), I, J);
        DrawBox(Canvas, Xs[J - Part.Column] - 1, Ys[I - Part.Row] - 1, Xs[J - Part.Column + 1] -
          Xs[J - Part.Column] + 1, Ys[I - Part.Row + 1] - Ys[I - Part.Row] + 1, 0, Ground);
      end;
  for I := 0 to High(Merges) do
  begin
    R := PartRect(Merges[I]);
    Style := FSheet.StyleAt(Merges[I].Row, Merges[I].Column);
    if Needs(Style) and NeedsFill <> 0 then
      DrawBox(Canvas, R.Left - 1, R.Top - 1, R.Right - R.Left + 1, R.Bottom - R.Top + 1, 0,
        Tint(FillOf(FDocument.Styles.Look(Style)), Merges[I].Row, Merges[I].Column))
    else
      DrawBox(Canvas, R.Left, R.Top, R.Right - R.Left - 1, R.Bottom - R.Top - 1, 0,
        Tint(clWhite, Merges[I].Row, Merges[I].Column));
  end;

  { Texts, also those that reach into the part from cells beside it }
  for I := Part.Row to Min(Part.LastRow, High(FSheet.State.Rows)) do
  begin
    if Ys[I - Part.Row + 1] <= Ys[I - Part.Row] then
      Continue;
    First := 0;
    with FSheet.State.Rows[I] do
    begin
      Last := Length(Cells);
      while First < Last do
      begin
        X := (First + Last) div 2;
        if Cells[X].Column < Part.Column then
          First := X + 1
        else
          Last := X;
      end;
      { The nearest one on the left that has a text }
      J := First - 1;
      while (J >= 0) and (Cells[J].Value.Kind = vkEmpty) do
        Dec(J);
      if J >= 0 then
        First := J;
      for J := First to High(Cells) do
      begin
        if Cells[J].Value.Kind = vkEmpty then
          Continue;
        if not MergeOf(I, Cells[J].Column, Merge) and not (Editing and (I = Row) and
          (Cells[J].Column = Column)) then
          DrawCell(Canvas, Context, I, Cells[J].Column, Part, Merge, Box);
        { And the nearest one on the right }
        if Cells[J].Column > Part.LastColumn then
          Break;
      end;
    end;
  end;
  for I := 0 to High(Merges) do
    if not (Editing and Merges[I].Contains(Row, Column)) then
      DrawCell(Canvas, Context, Merges[I].Row, Merges[I].Column, Part, Merges[I], Box);

  for I := Part.Row to Part.LastRow do
    if Ys[I - Part.Row + 1] > Ys[I - Part.Row] then
      for J := Part.Column to Part.LastColumn do
      begin
        if Xs[J - Part.Column + 1] <= Xs[J - Part.Column] then
          Continue;
        Style := FSheet.StyleAt(I, J);
        if Needs(Style) and NeedsLines = 0 then
          Continue;
        Sides := 15;
        if MergeOf(I, J, Merge) then
          Sides := Ord(J = Merge.Column) + 2 * Ord(I = Merge.Row) + 4 *
            Ord(J = Merge.LastColumn) + 8 * Ord(I = Merge.LastRow);
        Look := FDocument.Styles.Look(Style);
        DrawLines(Canvas, Look, Xs[J - Part.Column], Ys[I - Part.Row], Xs[J - Part.Column + 1],
          Ys[I - Part.Row + 1], Sides);
      end;

  { Where the rows and columns that stay end }
  if (FSheet.State.FrozenColumns > 0) and (Box.Right = FrozenRight) then
    DrawBox(Canvas, Box.Right - 1, Box.Top, 1, Box.Bottom - Box.Top, 0, FrozenColor);
  if (FSheet.State.FrozenRows > 0) and (Box.Bottom = FrozenBottom) then
    DrawBox(Canvas, Box.Left, Box.Bottom - 1, Box.Right - Box.Left, 1, 0, FrozenColor);

  { What is selected }
  if Length(Areas) > 1 then
    for I := 0 to High(Areas) do
      DrawFrame(Canvas, Areas[I], UiAccent, 1, False);
  for I := 0 to High(Frames) do
    DrawFrame(Canvas, Frames[I].Area, Frames[I].Color, 2, Frames[I].Dashed);
  if Filling then
    DrawFrame(Canvas, FillArea, UiAccent, 1, True);
  if Length(Areas) = 1 then
    DrawFrame(Canvas, Areas[0], UiAccent, 2, False)
  else
    DrawFrame(Canvas, WholeCell(Row, Column), UiAccent, 2, False);
  Handle := HandleRect;
  if Handle.Right > Handle.Left then
    DrawBox(Canvas, Handle.Left, Handle.Top, 7, 7, 0, UiAccent, clWhite);
  if Context <> nil then
    Context.RestoreState;
end;

procedure TSheetPicture.DrawHeaders(Canvas: TVectorCanvas; Context: TGraphicsContext);
var
  I, Place, Next, Edge: Integer;

  { 0 for a line without selected cells, 2 when all of it is selected }
  function Chosen(Axis: TSheetAxis; Index: Integer): Integer;
  var
    K: Integer;
  begin
    Result := 0;
    for K := 0 to High(Areas) do
      with Areas[K] do
        if Axis = saRow then
        begin
          if (Index >= Row) and (Index <= LastRow) then
            Result := Max(Result, 1 + Ord((Column = 0) and (LastColumn = MaxSheetColumns - 1)));
        end
        else if (Index >= Column) and (Index <= LastColumn) then
          Result := Max(Result, 1 + Ord((Row = 0) and (LastRow = MaxSheetRows - 1)));
  end;

  procedure Head(X, Y, Wide, High: Integer; const Text: string; State: Integer);
  var
    Size: Double;
    Ink: TColor;
  begin
    Ink := UiSecondary;
    if State > 0 then
    begin
      Ink := UiAccentDark;
      DrawBox(Canvas, X, Y, Wide, High, 0, UiAccentSoft);
    end;
    if State = 2 then
    begin
      Ink := clWhite;
      DrawBox(Canvas, X, Y, Wide, High, 0, UiAccent);
    end;
    Size := Max(8, 12 * Min(1, FScale));
    Canvas.FontSize := Size;
    Canvas.Font.Style := [];
    if (Canvas.TextWidth(Text) <= Wide - 2) and (High >= Size * 0.92) then
      DrawLabel(Canvas, X + (Wide - Canvas.TextWidth(Text)) / 2, Y + High / 2, Text, Size, Ink);
  end;

  { Stop is the first one that is not drawn any more. }
  procedure Columns(First, Stop, Limit: Integer);
  begin
    I := First;
    while I < Stop do
    begin
      Place := FHeaderWidth + Round((ColumnLeft(I) - ScrollX * Ord(I >=
        FSheet.State.FrozenColumns)) * FScale);
      if Place >= Limit then
        Break;
      { Rounded in the same way as the cells below it }
      Next := FHeaderWidth + Round((ColumnLeft(I + 1) - ScrollX * Ord(I >=
        FSheet.State.FrozenColumns)) * FScale);
      if Next > Place then
      begin
        Head(Place, 0, Next - Place - 1, SheetHeaderHeight - 1, ColumnName(I),
          Chosen(saColumn, I));
        DrawBox(Canvas, Next - 1, 0, 1, SheetHeaderHeight, 0, UiBorderStrong);
      end;
      Inc(I);
    end;
  end;

  procedure Rows(First, Stop, Limit: Integer);
  begin
    I := First;
    while I < Stop do
    begin
      Place := SheetHeaderHeight + Round((RowTop(I) - ScrollY * Ord(I >=
        FSheet.State.FrozenRows)) * FScale);
      if Place >= Limit then
        Break;
      Next := SheetHeaderHeight + Round((RowTop(I + 1) - ScrollY * Ord(I >=
        FSheet.State.FrozenRows)) * FScale);
      if Next > Place then
      begin
        Head(0, Place, FHeaderWidth - 1, Next - Place - 1, IntToStr(I + 1), Chosen(saRow, I));
        DrawBox(Canvas, 0, Next - 1, FHeaderWidth, 1, 0, UiBorderStrong);
      end;
      Inc(I);
    end;
  end;

begin
  Canvas.Font := FFont;
  DrawBox(Canvas, 0, 0, Width, SheetHeaderHeight, 0, UiSubtle);
  DrawBox(Canvas, 0, 0, FHeaderWidth, Height, 0, UiSubtle);
  Edge := FrozenRight;
  if Context <> nil then
  begin
    Context.SaveState;
    Context.ClipRect(Rect(Edge, 0, Width, SheetHeaderHeight));
  end;
  Columns(ColumnAt(Edge), MaxSheetColumns, Width);
  if Context <> nil then
    Context.RestoreState;
  if FSheet.State.FrozenColumns > 0 then
  begin
    DrawBox(Canvas, FHeaderWidth, 0, Edge - FHeaderWidth, SheetHeaderHeight, 0, UiSubtle);
    Columns(0, FSheet.State.FrozenColumns, Min(Edge, Width));
  end;
  Edge := FrozenBottom;
  if Context <> nil then
  begin
    Context.SaveState;
    Context.ClipRect(Rect(0, Edge, FHeaderWidth, Height));
  end;
  Rows(RowAt(Edge), MaxSheetRows, Height);
  if Context <> nil then
    Context.RestoreState;
  if FSheet.State.FrozenRows > 0 then
  begin
    DrawBox(Canvas, 0, SheetHeaderHeight, FHeaderWidth, Edge - SheetHeaderHeight, 0, UiSubtle);
    Rows(0, FSheet.State.FrozenRows, Min(Edge, Height));
  end;
  { The corner selects everything. }
  DrawBox(Canvas, 0, 0, FHeaderWidth, SheetHeaderHeight, 0, UiSubtle);
  Office.Ui.DrawLines(Canvas, Format('M%d 7V17H%dZ', [FHeaderWidth - 8, FHeaderWidth - 18]),
    UiBorderStrong, 1.5);
  DrawBox(Canvas, 0, SheetHeaderHeight - 1, Width, 1, 0, UiBorderStrong);
  DrawBox(Canvas, FHeaderWidth - 1, 0, 1, Height, 0, UiBorderStrong);
end;

procedure TSheetPicture.Draw(Canvas: TVectorCanvas; Context: TGraphicsContext);
var
  FrozenY, FrozenX, FirstRow, FirstColumn, LastRow, LastColumn, Stay: Integer;
begin
  Arrange;
  LastRow := RowAt(Height);
  LastColumn := ColumnAt(Width);
  FrozenY := FrozenBottom;
  FrozenX := FrozenRight;
  FirstRow := RowAt(FrozenY);
  FirstColumn := ColumnAt(FrozenX);
  DrawPane(Canvas, Context, CellArea(FirstRow, FirstColumn, Max(FirstRow, LastRow),
    Max(FirstColumn, LastColumn)), Rect(FrozenX, FrozenY, Width, Height));
  Stay := FSheet.State.FrozenRows;
  if Stay > 0 then
    DrawPane(Canvas, Context, CellArea(0, FirstColumn, Stay - 1, Max(FirstColumn, LastColumn)),
      Rect(FrozenX, SheetHeaderHeight, Width, Min(Height, FrozenY)));
  if FSheet.State.FrozenColumns > 0 then
  begin
    DrawPane(Canvas, Context, CellArea(FirstRow, 0, Max(FirstRow, LastRow),
      FSheet.State.FrozenColumns - 1), Rect(FHeaderWidth, FrozenY, Min(Width, FrozenX), Height));
    if Stay > 0 then
      DrawPane(Canvas, Context, CellArea(0, 0, Stay - 1, FSheet.State.FrozenColumns - 1),
        Rect(FHeaderWidth, SheetHeaderHeight, Min(Width, FrozenX), Min(Height, FrozenY)));
  end;
  DrawHeaders(Canvas, Context);
end;

end.
