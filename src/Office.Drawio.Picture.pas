{ The picture of a page of a diagram. The same picture goes on the screen and into files. Where
  things are comes from Office.Drawio.Layout, and how they look from Office.Drawio.Shapes. }
unit Office.Drawio.Picture;

{$mode delphi}{$H+}

interface

uses
  Classes, Contnrs, SysUtils, Vcl.Graphics, Vcl.VectorGraphics, Office.Drawio.Style,
  Office.Drawio.Document, Office.Drawio.Layout, Office.Drawio.Shapes, Office.Drawio.Text;

type
  { What is seen of one cell }
  TCellPicture = class
  private
    FMarks: TList;
    function GetCount: Integer;
    function GetMark(Index: Integer): TDiagramMark;
  public
    Place: TCellPlace;
    { nil when there is none }
    Text: TDiagramLabel;
    Bounds: TDiagramRect;
    constructor Create;
    destructor Destroy; override;
    property Count: Integer read GetCount;
    property Marks[Index: Integer]: TDiagramMark read GetMark; default;
  end;

  TDiagramPicture = class
  private
    FBounds: TDiagramRect;
    FCells: TObjectList;
    FGround: TColor;
    { By their address. One that cannot be shown is nil. }
    FImages: TStringList;
    FLayout: TDiagramLayout;
    FPainter: TShapePainter;
    FWriter: TLabelWriter;
    procedure DrawImage(Canvas: TVectorCanvas; Mark: TDiagramMark);
    procedure DrawMark(Canvas: TVectorCanvas; Mark: TDiagramMark; Path: TVectorPath);
    procedure DrawText(Canvas: TVectorCanvas; Text: TDiagramLabel);
    function FindImage(const Address: string): TPicture;
    function GetCell(Index: Integer): TCellPicture;
    function GetCount: Integer;
  public
    constructor Create;
    destructor Destroy; override;
    procedure Build(Page: TDiagramPage);
    procedure Draw(Canvas: TVectorCanvas); overload;
    { Leaves out what cannot be seen in Area }
    procedure Draw(Canvas: TVectorCanvas; const Area: TDiagramRect); overload;
    function Find(const Id: string): TCellPicture;
    { The cell in front at a point, or nil. Near is how far from a line still counts. }
    function CellAt(X, Y, Near: Double; OnlyShapes: Boolean = False): TCellPlace;
    { The page as a file in the SVG format. A file with the diagram inside has its XML in Content. }
    function ToSvg(const Content: string = ''): string;
    { The page as a file in the PNG format }
    function ToPng(Scale: Double = 1): TBytes;
    { Around everything that is shown. All zero for an empty page. }
    property Bounds: TDiagramRect read FBounds;
    property Ground: TColor read FGround;
    property Layout: TDiagramLayout read FLayout;
    { Back to front }
    property Count: Integer read GetCount;
    property Cells[Index: Integer]: TCellPicture read GetCell; default;
  end;

{ A colour as styles have it: "#rgb", "#rrggbb", "rgb(…)" or a name }
function DiagramColor(const Text: string; Default: TColor = clNone): TColor;

implementation

uses
  Math, StrUtils, Vcl.Imaging.pngimage, Vcl.Imaging.jpeg, Office.Drawio.Xml;

const
  { Around the page in a file }
  Margin = 10;
  { The most pixels that a picture file gets, and that one within the diagram may have }
  MaxPixels = 60000000;

type
  TNamedColor = record
    Name: string;
    { $RRGGBB }
    Value: Integer;
  end;

const
  ColorNames: array[0..39] of TNamedColor = (
    (Name: 'black'; Value: $000000), (Name: 'white'; Value: $FFFFFF),
    (Name: 'red'; Value: $FF0000), (Name: 'green'; Value: $008000),
    (Name: 'blue'; Value: $0000FF), (Name: 'yellow'; Value: $FFFF00),
    (Name: 'orange'; Value: $FFA500), (Name: 'purple'; Value: $800080),
    (Name: 'gray'; Value: $808080), (Name: 'grey'; Value: $808080),
    (Name: 'pink'; Value: $FFC0CB), (Name: 'brown'; Value: $A52A2A),
    (Name: 'cyan'; Value: $00FFFF), (Name: 'aqua'; Value: $00FFFF),
    (Name: 'magenta'; Value: $FF00FF), (Name: 'fuchsia'; Value: $FF00FF),
    (Name: 'lime'; Value: $00FF00), (Name: 'navy'; Value: $000080),
    (Name: 'teal'; Value: $008080), (Name: 'silver'; Value: $C0C0C0),
    (Name: 'maroon'; Value: $800000), (Name: 'olive'; Value: $808000),
    (Name: 'gold'; Value: $FFD700), (Name: 'indigo'; Value: $4B0082),
    (Name: 'violet'; Value: $EE82EE), (Name: 'lightgray'; Value: $D3D3D3),
    (Name: 'lightgrey'; Value: $D3D3D3), (Name: 'darkgray'; Value: $A9A9A9),
    (Name: 'darkgrey'; Value: $A9A9A9), (Name: 'dimgray'; Value: $696969),
    (Name: 'lightblue'; Value: $ADD8E6), (Name: 'darkblue'; Value: $00008B),
    (Name: 'lightgreen'; Value: $90EE90), (Name: 'darkgreen'; Value: $006400),
    (Name: 'darkred'; Value: $8B0000), (Name: 'lightyellow'; Value: $FFFFE0),
    (Name: 'skyblue'; Value: $87CEEB), (Name: 'beige'; Value: $F5F5DC),
    (Name: 'whitesmoke'; Value: $F5F5F5), (Name: 'tomato'; Value: $FF6347));

function DiagramColor(const Text: string; Default: TColor): TColor;
var
  S: string;
  Value, I, Start: Integer;
  Parts: array[0..2] of Double;
begin
  Result := Default;
  S := LowerCase(Trim(Text));
  if S = '' then Exit;
  if S[1] = '#' then
  begin
    if Length(S) in [4, 5] then
      S := '#' + S[2] + S[2] + S[3] + S[3] + S[4] + S[4];
    if (Length(S) < 7) or not TryStrToInt('$' + Copy(S, 2, 6), Value) then Exit;
    Exit(RGB(Value shr 16, (Value shr 8) and $FF, Value and $FF));
  end;
  if (Copy(S, 1, 4) = 'rgb(') or (Copy(S, 1, 5) = 'rgba(') then
  begin
    Start := Pos('(', S) + 1;
    for I := 0 to 2 do
    begin
      Value := Start;
      while (Value <= Length(S)) and not (S[Value] in [',', ')', '/']) do
        Inc(Value);
      if not ReadNumber(Trim(Copy(S, Start, Value - Start)), Parts[I]) then Exit;
      Parts[I] := EnsureRange(Parts[I], 0, 255);
      Start := Value + 1;
    end;
    Exit(RGB(Round(Parts[0]), Round(Parts[1]), Round(Parts[2])));
  end;
  for I := 0 to High(ColorNames) do
    if ColorNames[I].Name = S then
      with ColorNames[I] do
        Exit(RGB(Value shr 16, (Value shr 8) and $FF, Value and $FF));
end;

{ Alpha parts of Color over Ground }
function Blend(Color, Ground: TColor; Alpha: Double): TColor;

  function Part(Shift: Integer): Integer;
  begin
    Result := Round(((Color shr Shift) and $FF) * Alpha +
      ((Ground shr Shift) and $FF) * (1 - Alpha));
  end;

begin
  if (Color = clNone) or (Alpha >= 1) then Exit(Color);
  if Alpha <= 0 then Exit(clNone);
  Result := RGB(Part(0), Part(8), Part(16));
end;

{ TCellPicture }

constructor TCellPicture.Create;
begin
  inherited Create;
  FMarks := TList.Create;
end;

destructor TCellPicture.Destroy;
var
  I: Integer;
begin
  if FMarks <> nil then
    for I := 0 to FMarks.Count - 1 do
      TObject(FMarks[I]).Free;
  FMarks.Free;
  Text.Free;
  inherited Destroy;
end;

function TCellPicture.GetCount: Integer;
begin
  Result := FMarks.Count;
end;

function TCellPicture.GetMark(Index: Integer): TDiagramMark;
begin
  Result := TDiagramMark(FMarks[Index]);
end;

{ TDiagramPicture }

constructor TDiagramPicture.Create;
begin
  inherited Create;
  FCells := TObjectList.Create;
  FImages := TStringList.Create;
  FImages.CaseSensitive := True;
  FImages.OwnsObjects := True;
  FPainter := TShapePainter.Create;
  FWriter := TLabelWriter.Create;
  FGround := clWhite;
end;

destructor TDiagramPicture.Destroy;
begin
  FCells.Free;
  FLayout.Free;
  FImages.Free;
  FPainter.Free;
  FWriter.Free;
  inherited Destroy;
end;

function TDiagramPicture.GetCell(Index: Integer): TCellPicture;
begin
  Result := TCellPicture(FCells[Index]);
end;

function TDiagramPicture.GetCount: Integer;
begin
  Result := FCells.Count;
end;

function TDiagramPicture.Find(const Id: string): TCellPicture;
var
  Place: TCellPlace;
  I: Integer;
begin
  Place := FLayout.Find(Id);
  if Place <> nil then
    for I := 0 to Count - 1 do
      if Cells[I].Place = Place then Exit(Cells[I]);
  Result := nil;
end;

procedure TDiagramPicture.Build(Page: TDiagramPage);
var
  Cell: TCellPicture;
  I, J: Integer;
begin
  FCells.Clear;
  FreeAndNil(FLayout);
  FLayout := TDiagramLayout.Create(Page);
  FGround := clWhite;
  if Page.Model <> nil then
    FGround := DiagramColor(PlainColour(Page.Model.Attribute('background'), '#ffffff'), clWhite);
  FBounds := DiagramRect(0, 0, 0, 0);
  for I := 0 to FLayout.Count - 1 do
  begin
    Cell := TCellPicture.Create;
    FCells.Add(Cell);
    Cell.Place := FLayout[I];
    Cell.Bounds := Cell.Place.Bounds;
    if not Cell.Place.IsEdge or Cell.Place.Placed then
    begin
      FPainter.Clear;
      FPainter.Paint(Cell.Place);
      Cell.FMarks.Free;
      Cell.FMarks := FPainter.TakeMarks;
      for J := 0 to Cell.Count - 1 do
        if Cell[J].Picture = '' then
          Cell.Bounds := JoinRects(Cell.Bounds, Cell[J].Bounds);
      Cell.Text := FWriter.Write(Cell.Place);
      if Cell.Text <> nil then
        Cell.Bounds := JoinRects(Cell.Bounds, Cell.Text.Box);
    end;
    if I = 0 then
      FBounds := Cell.Bounds
    else
      FBounds := JoinRects(FBounds, Cell.Bounds);
  end;
end;

{ Only pictures that are in the file. Nothing is loaded from the internet. }
function TDiagramPicture.FindImage(const Address: string): TPicture;
var
  Data: TBytes;
  Stream: TBytesStream;
  Graphic: TGraphic;
  I: Integer;
begin
  I := FImages.IndexOf(Address);
  if I >= 0 then
    Exit(TPicture(FImages.Objects[I]));
  Result := nil;
  Graphic := nil;
  I := Pos(',', Address);
  if (I > 0) and StartsText('data:image/', Address) and
    DecodeBase64(Copy(Address, I + 1, MaxInt), Data) and (Length(Data) > 24) then
  begin
    if (Data[0] = $89) and (Data[1] = Ord('P')) then
    begin
      { A small file can have a picture that needs all of the memory. }
      if Int64(BEtoN(PLongWord(@Data[16])^)) * BEtoN(PLongWord(@Data[20])^) <= MaxPixels then
        Graphic := TPngImage.Create;
    end
    else if (Data[0] = $FF) and (Data[1] = $D8) then
      Graphic := TJPEGImage.Create;
    if Graphic <> nil then
    begin
      Stream := TBytesStream.Create(Data);
      try
        try
          Graphic.LoadFromStream(Stream);
          if (Graphic.Width > 0) and (Graphic.Height > 0) then
          begin
            Result := TPicture.Create;
            Result.Assign(Graphic);
          end;
        except
          { It is not a picture, whatever its name says. }
          on Exception do
            FreeAndNil(Result);
        end;
      finally
        Stream.Free;
        Graphic.Free;
      end;
    end;
  end;
  FImages.AddObject(Address, Result);
end;

procedure TDiagramPicture.DrawImage(Canvas: TVectorCanvas; Mark: TDiagramMark);
var
  Image: TPicture;
  Path: TVectorPath;
  Box: TDiagramRect;
  Factor: Double;
begin
  Box := Mark.PictureBox;
  if (Box.Width <= 0) or (Box.Height <= 0) then Exit;
  Image := FindImage(Mark.Picture);
  if Image = nil then
  begin
    { A frame with a cross, for one that cannot be shown }
    Path := TVectorPath.Create;
    try
      Path.Rectangle(Box.X, Box.Y, Box.Width, Box.Height);
      Path.MoveTo(Box.X, Box.Y);
      Path.LineTo(Box.X + Box.Width, Box.Y + Box.Height);
      Path.MoveTo(Box.X + Box.Width, Box.Y);
      Path.LineTo(Box.X, Box.Y + Box.Height);
      Canvas.FillColor := clNone;
      Canvas.StrokeColor := RGB(200, 200, 200);
      Canvas.StrokeWidth := 1;
      Canvas.SetDash([]);
      Canvas.DrawPath(Path);
    finally
      Path.Free;
    end;
    Exit;
  end;
  if Mark.KeepsShape then
  begin
    Factor := Min(Box.Width / Image.Width, Box.Height / Image.Height);
    Box.X := Box.X + (Box.Width - Image.Width * Factor) / 2;
    Box.Y := Box.Y + (Box.Height - Image.Height * Factor) / 2;
    Box.Width := Image.Width * Factor;
    Box.Height := Image.Height * Factor;
  end;
  Canvas.DrawGraphic(Box.X, Box.Y, Box.Width, Box.Height, Image.Graphic);
end;

procedure TDiagramPicture.DrawMark(Canvas: TVectorCanvas; Mark: TDiagramMark; Path: TVectorPath);

  procedure Trace(DX, DY: Double);
  var
    I: Integer;
  begin
    Path.Clear;
    for I := 0 to High(Mark.Steps) do
      with Mark.Steps[I] do
        case Kind of
          skMove: Path.MoveTo(X + DX, Y + DY);
          skLine: Path.LineTo(X + DX, Y + DY);
          skCurve: Path.CurveTo(X1 + DX, Y1 + DY, X2 + DX, Y2 + DY, X + DX, Y + DY);
          skClose: Path.Close;
        end;
  end;

var
  Fill, Stroke, Second: TColor;
begin
  if Mark.Picture <> '' then
  begin
    DrawImage(Canvas, Mark);
    Exit;
  end;
  Fill := DiagramColor(Mark.Fill);
  Second := DiagramColor(Mark.Gradient);
  { There is no brush that changes its color, so the shape gets the one in the middle. }
  if (Fill <> clNone) and (Second <> clNone) then
    Fill := Blend(Fill, Second, 0.5);
  Fill := Blend(Fill, FGround, Mark.FillAlpha);
  Stroke := Blend(DiagramColor(Mark.Stroke), FGround, Mark.StrokeAlpha);
  if Mark.StrokeWidth <= 0 then
    Stroke := clNone;
  if (Fill = clNone) and (Stroke = clNone) then Exit;
  Canvas.StrokeWidth := Mark.StrokeWidth;
  if Mark.Shadow then
  begin
    Canvas.SetDash([]);
    Canvas.FillColor := clNone;
    Canvas.StrokeColor := clNone;
    if Fill <> clNone then
      Canvas.FillColor := Blend(RGB(128, 128, 128), FGround, 0.4)
    else
      Canvas.StrokeColor := Blend(RGB(128, 128, 128), FGround, 0.4);
    Trace(2, 3);
    Canvas.DrawPath(Path);
  end;
  Canvas.FillColor := Fill;
  Canvas.StrokeColor := Stroke;
  Canvas.SetDash(Mark.Dash);
  Trace(0, 0);
  Canvas.DrawPath(Path);
  Canvas.SetDash([]);
end;

procedure TDiagramPicture.DrawText(Canvas: TVectorCanvas; Text: TDiagramLabel);
var
  Path: TVectorPath;
  Piece: TLabelPiece;
  Rule: TDiagramRect;
begin
  if Text.Alpha <= 0 then Exit;
  if (Text.Ground <> '') or (Text.Border <> '') or (Text.Rules <> nil) then
  begin
    Path := TVectorPath.Create;
    try
      Path.Rectangle(Text.Box.X, Text.Box.Y, Text.Box.Width, Text.Box.Height);
      Canvas.FillColor := Blend(DiagramColor(Text.Ground), FGround, Text.Alpha);
      Canvas.StrokeColor := Blend(DiagramColor(Text.Border), FGround, Text.Alpha);
      Canvas.StrokeWidth := 1;
      Canvas.SetDash([]);
      Canvas.DrawPath(Path);
      for Rule in Text.Rules do
      begin
        Path.Clear;
        Path.MoveTo(Rule.X, Rule.Y);
        Path.LineTo(Rule.X + Rule.Width, Rule.Y);
        Canvas.StrokeColor := Blend(clGray, FGround, Text.Alpha);
        Canvas.DrawPath(Path);
      end;
    finally
      Path.Free;
    end;
  end;
  for Piece in Text.Pieces do
  begin
    SetLetters(Canvas, Piece.Letters);
    Canvas.Font.Color := Blend(DiagramColor(Piece.Letters.Color, clBlack), FGround, Text.Alpha);
    if Text.Upwards then
      Canvas.DrawTextUp(Piece.X, Piece.Y, Piece.Text)
    else
      Canvas.DrawText(Piece.X, Piece.Y, Piece.Text);
  end;
end;

procedure TDiagramPicture.Draw(Canvas: TVectorCanvas);
begin
  Draw(Canvas, DiagramRect(FBounds.X - 1000, FBounds.Y - 1000, FBounds.Width + 2000,
    FBounds.Height + 2000));
end;

procedure TDiagramPicture.Draw(Canvas: TVectorCanvas; const Area: TDiagramRect);
const
  { Lines are wider than their points say, and shadows lie beside them. }
  Edge = 20;
var
  Cell: TCellPicture;
  Path: TVectorPath;
  I, J: Integer;
begin
  Path := TVectorPath.Create;
  try
    for I := 0 to Count - 1 do
    begin
      Cell := Cells[I];
      with Cell.Bounds do
        if (X > Area.X + Area.Width + Edge) or (X + Width < Area.X - Edge) or
          (Y > Area.Y + Area.Height + Edge) or (Y + Height < Area.Y - Edge) then
          Continue;
      for J := 0 to Cell.Count - 1 do
        DrawMark(Canvas, Cell[J], Path);
      if Cell.Text <> nil then
        DrawText(Canvas, Cell.Text);
    end;
  finally
    Path.Free;
  end;
end;

function TDiagramPicture.CellAt(X, Y, Near: Double; OnlyShapes: Boolean): TCellPlace;
var
  Cell: TCellPicture;
  Turned: TDiagramPoint;
  I, J: Integer;
begin
  for I := Count - 1 downto 0 do
  begin
    Cell := Cells[I];
    if OnlyShapes and Cell.Place.IsEdge then Continue;
    if not RectHolds(DiagramRect(Cell.Bounds.X - Near - 5, Cell.Bounds.Y - Near - 5,
      Cell.Bounds.Width + 2 * Near + 10, Cell.Bounds.Height + 2 * Near + 10), X, Y) then
      Continue;
    if (Cell.Text <> nil) and RectHolds(Cell.Text.Box, X, Y) then
      Exit(Cell.Place);
    for J := 0 to Cell.Count - 1 do
      if Cell[J].Holds(X, Y, Near) then
        Exit(Cell.Place);
    { A shape without a filling is also taken at its middle, but a group is not. }
    if Cell.Place.IsEdge or (Cell.Count = 0) or
      not Cell.Place.Style.Flag('pointerEvents', True) then Continue;
    Turned := TurnPoint(X, Y, -Cell.Place.Rotation, Cell.Place.CenterX, Cell.Place.CenterY);
    if RectHolds(Cell.Place.Box, Turned.X, Turned.Y) and (Cell[0].Fill = '') and
      (Cell[0].Picture = '') then
      Exit(Cell.Place);
    if (Cell[0].Picture <> '') and RectHolds(Cell[0].PictureBox, Turned.X, Turned.Y) then
      Exit(Cell.Place);
  end;
  Result := nil;
end;

function TDiagramPicture.ToSvg(const Content: string): string;
var
  Canvas: TSvgCanvas;
  Path: TVectorPath;
begin
  Canvas := TSvgCanvas.Create(Max(1, FBounds.Width) + 2 * Margin,
    Max(1, FBounds.Height) + 2 * Margin);
  Path := TVectorPath.Create;
  try
    Canvas.FallbackFonts := '-apple-system, sans-serif';
    Path.Rectangle(0, 0, Max(1, FBounds.Width) + 2 * Margin, Max(1, FBounds.Height) + 2 * Margin);
    Canvas.FillColor := FGround;
    Canvas.StrokeColor := clNone;
    Canvas.DrawPath(Path);
    Canvas.OffsetX := Margin - FBounds.X;
    Canvas.OffsetY := Margin - FBounds.Y;
    Draw(Canvas);
    Result := Canvas.Content;
  finally
    Path.Free;
    Canvas.Free;
  end;
  if Content <> '' then
    Result := StringReplace(Result, '<svg ', '<svg content="' + EscapeAttribute(Content) + '" ', []);
end;

function TDiagramPicture.ToPng(Scale: Double): TBytes;
var
  Bitmap: TBitmap;
  Canvas: TVectorCanvas;
  Png: TPngImage;
  Stream: TBytesStream;
  Width, Height: Double;
begin
  Width := Max(1, FBounds.Width) + 2 * Margin;
  Height := Max(1, FBounds.Height) + 2 * Margin;
  Scale := Min(Scale, Sqrt(MaxPixels / (Width * Height)));
  Bitmap := TBitmap.Create;
  Png := TPngImage.Create;
  Stream := TBytesStream.Create(nil);
  Canvas := nil;
  try
    Bitmap.PixelFormat := pf24bit;
    Bitmap.SetSize(Ceil(Width * Scale), Ceil(Height * Scale));
    Bitmap.Canvas.Brush.Color := FGround;
    Bitmap.Canvas.FillRect(Classes.Rect(0, 0, Bitmap.Width, Bitmap.Height));
    Canvas := TVectorCanvas.Create(Bitmap.Canvas);
    Canvas.Scale := Scale;
    Canvas.OffsetX := (Margin - FBounds.X) * Scale;
    Canvas.OffsetY := (Margin - FBounds.Y) * Scale;
    Draw(Canvas);
    Png.Assign(Bitmap);
    Png.SaveToStream(Stream);
    Result := Copy(Stream.Bytes, 0, Stream.Size);
  finally
    Canvas.Free;
    Stream.Free;
    Png.Free;
    Bitmap.Free;
  end;
end;

end.
