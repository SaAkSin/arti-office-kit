{ Draws the pages of a Word document. }
unit Office.Word.Paint;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Vcl.Graphics, Vcl.VectorGraphics, Office.Drawio.Xml, Office.Word.Types,
  Office.Word.Styles, Office.Word.Content, Office.Word.Document, Office.Word.Lines,
  Office.Word.Fonts, Office.Word.Pages;

type
  { Text that is still being put together. It stands at a place, but is not in the document. }
  TWordTyping = record
    Story: TWordStory;
    Place: TWordPlace;
    Text: string;
  end;

  TWordPainter = class
  private
    FPages: TWordPages;
    FPath: TVectorPath;
    { Pictures by the name of their part. One that cannot be shown is nil. }
    FPictures: TStringList;
    FShowsGridlines: Boolean;
    { What is selected on the page that is drawn }
    FAreas: TWordAreas;
    function FindPicture(const Part: string; Shape: TWordShape): TPicture;
    procedure DrawRule(Canvas: TVectorCanvas; const Border: TWordBorder; X, Y, Width,
      Height: Double);
    procedure DrawLine(Canvas: TVectorCanvas; const Item: TWordItem);
    procedure DrawBit(Canvas: TVectorCanvas; const Bit: TWordBit; const Pen: TWordPen; X,
      Baseline: Double);
    procedure DrawLetters(Canvas: TVectorCanvas; const Pen: TWordPen; X, Baseline: Double;
      const Text: string);
    procedure DrawUnderline(Canvas: TVectorCanvas; const Kind: string; Color: TColor; X, Y,
      Width, Size: Double);
    procedure DrawDrawing(Canvas: TVectorCanvas; const Item: TWordItem);
    procedure DrawShape(Canvas: TVectorCanvas; const Item: TWordItem; Shape: TWordShape);
    procedure DrawTyping(Canvas: TVectorCanvas; const Item: TWordItem);
    procedure DrawList(Canvas: TVectorCanvas; List: TWordItemList; HasSelection: Boolean);
    procedure DrawPageBorders(Canvas: TVectorCanvas; Page: TWordPage);
    procedure Segment(Canvas: TVectorCanvas; X1, Y1, X2, Y2, Width: Double; Color: TColor;
      const Dash: array of Double);
    { A color of DrawingML with what is done to it. False when there is none. }
    function ShapeColor(Node: TXmlNode; out Color: TColor): Boolean;
  public
    Typing: TWordTyping;
    { clNone does not show what is selected. }
    SelectionColor: TColor;
    constructor Create(APages: TWordPages);
    destructor Destroy; override;
    { The corner of the page is at 0, 0, and a point is one unit. FadesHead draws the header and
      the footer lighter, FadesBody the text. }
    procedure DrawPage(Canvas: TVectorCanvas; Index: Integer; FadesHead: Boolean = False;
      FadesBody: Boolean = False);
    procedure ClearPictures;
    { Thin lines where a table has no borders. They are not printed. }
    property ShowsGridlines: Boolean read FShowsGridlines write FShowsGridlines;
  end;

{ The graphic in some bytes: PNG, JPEG or BMP. Nil for anything else. }
function LoadGraphic(const Data: TBytes): TPicture;
function GraphicExtension(const Data: TBytes): string;

implementation

uses
  Math, Vcl.Imaging.pngimage, Vcl.Imaging.jpeg, Office.Ui;

const
  MaxPixels = 100000000;
  GridColor = TColor($DCD6D0);

function GraphicExtension(const Data: TBytes): string;
begin
  Result := '';
  if Length(Data) < 25 then Exit;
  if (Data[0] = $89) and (Data[1] = Ord('P')) then
    Result := 'png'
  else if (Data[0] = $FF) and (Data[1] = $D8) then
    Result := 'jpeg'
  else if (Data[0] = Ord('B')) and (Data[1] = Ord('M')) then
    Result := 'bmp'
  else if (Data[0] = Ord('G')) and (Data[1] = Ord('I')) and (Data[2] = Ord('F')) then
    Result := 'gif';
end;

function LoadGraphic(const Data: TBytes): TPicture;
var
  Graphic: TGraphic;
  Stream: TBytesStream;
  Kind: string;
begin
  Result := nil;
  Graphic := nil;
  Kind := GraphicExtension(Data);
  if Kind = 'png' then
  begin
    { A small file can have a picture that needs all of the memory. }
    if Int64(BEtoN(PLongWord(@Data[16])^)) * BEtoN(PLongWord(@Data[20])^) <= MaxPixels then
      Graphic := TPngImage.Create;
  end
  else if Kind = 'jpeg' then
    Graphic := TJPEGImage.Create
  else if Kind = 'bmp' then
    Graphic := TBitmap.Create;
  if Graphic = nil then Exit;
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

{ TWordPainter }

constructor TWordPainter.Create(APages: TWordPages);
begin
  inherited Create;
  FPages := APages;
  FPath := TVectorPath.Create;
  FPictures := TStringList.Create;
  SelectionColor := clNone;
end;

destructor TWordPainter.Destroy;
begin
  ClearPictures;
  FPictures.Free;
  FPath.Free;
  inherited;
end;

procedure TWordPainter.ClearPictures;
var
  I: Integer;
begin
  for I := 0 to FPictures.Count - 1 do
    FPictures.Objects[I].Free;
  FPictures.Clear;
end;

function TWordPainter.FindPicture(const Part: string; Shape: TWordShape): TPicture;
var
  Name, Key: string;
  Index: Integer;
  Whole: TPicture;
  Bitmap: TBitmap;
  Width, Height: Integer;
begin
  Name := FPages.Document.Package.Target(Part, Shape.Picture);
  Key := Name;
  if (Shape.CropLeft + Shape.CropRight > 0.001) or (Shape.CropTop + Shape.CropBottom > 0.001)
    then
    Key := Format('%s %.4f %.4f %.4f %.4f', [Name, Shape.CropLeft, Shape.CropTop,
      Shape.CropRight, Shape.CropBottom]);
  Index := FPictures.IndexOf(Key);
  if Index >= 0 then
    Exit(TPicture(FPictures.Objects[Index]));
  Result := nil;
  if Name <> '' then
    Result := LoadGraphic(FPages.Document.Package.Read(Name));
  if (Result <> nil) and (Key <> Name) then
  begin
    { Only the part that is left }
    Whole := Result;
    Width := Round(Whole.Width * (1 - Shape.CropLeft - Shape.CropRight));
    Height := Round(Whole.Height * (1 - Shape.CropTop - Shape.CropBottom));
    if (Width > 0) and (Height > 0) then
    begin
      Bitmap := TBitmap.Create;
      try
        Bitmap.SetSize(Width, Height);
        Bitmap.Canvas.Draw(-Round(Whole.Width * Shape.CropLeft), -Round(Whole.Height *
          Shape.CropTop), Whole.Graphic);
        Result := TPicture.Create;
        Result.Assign(Bitmap);
      finally
        Bitmap.Free;
        Whole.Free;
      end;
    end;
  end;
  FPictures.AddObject(Key, Result);
end;

procedure TWordPainter.Segment(Canvas: TVectorCanvas; X1, Y1, X2, Y2, Width: Double;
  Color: TColor; const Dash: array of Double);
begin
  Canvas.FillColor := clNone;
  Canvas.StrokeColor := Color;
  Canvas.StrokeWidth := Width;
  Canvas.SetDash(Dash);
  FPath.Clear;
  FPath.MoveTo(X1, Y1);
  FPath.LineTo(X2, Y2);
  Canvas.DrawPath(FPath);
  Canvas.SetDash([]);
end;

procedure TWordPainter.DrawRule(Canvas: TVectorCanvas; const Border: TWordBorder; X, Y, Width,
  Height: Double);
var
  Color: TColor;
  Size, Across, Down: Double;

  procedure Draw(Shift, Size: Double; const Dash: array of Double);
  begin
    Segment(Canvas, X + Shift * Across, Y + Shift * Down, X + Width + Shift * Across,
      Y + Height + Shift * Down, Size, Color, Dash);
  end;

begin
  if not Border.IsDrawn then Exit;
  Color := WordColor(Border.Color, clBlack);
  Size := Max(0.25, Border.Width);
  Across := Ord(Width = 0);
  Down := Ord(Width <> 0);
  if (Border.Style = 'double') or (Border.Style = 'thinThickSmallGap') or
    (Border.Style = 'thickThinSmallGap') then
  begin
    Draw(-Size, Size, []);
    Draw(Size, Size, []);
  end
  else if Border.Style = 'triple' then
  begin
    Draw(-Size * 2, Size, []);
    Draw(0, Size, []);
    Draw(Size * 2, Size, []);
  end
  else if Border.Style = 'dotted' then
    Draw(0, Size, [Size, Size * 2])
  else if (Border.Style = 'dashed') or (Border.Style = 'dashSmallGap') then
    Draw(0, Size, [Size * 4, Size * 3])
  else if Border.Style = 'dotDash' then
    Draw(0, Size, [Size * 5, Size * 2, Size, Size * 2])
  else if Border.Style = 'dotDotDash' then
    Draw(0, Size, [Size * 5, Size * 2, Size, Size * 2, Size, Size * 2])
  else
    Draw(0, Size, []);
end;

procedure TWordPainter.DrawUnderline(Canvas: TVectorCanvas; const Kind: string; Color: TColor;
  X, Y, Width, Size: Double);
var
  Thick, At: Double;
  Down: Boolean;
begin
  Thick := Max(0.4, Size / 18);
  Y := Y + Size * 0.13;
  if (Kind = 'double') or (Kind = 'wavyDouble') then
  begin
    Segment(Canvas, X, Y - Thick, X + Width, Y - Thick, Thick * 0.8, Color, []);
    Segment(Canvas, X, Y + Thick, X + Width, Y + Thick, Thick * 0.8, Color, []);
  end
  else if Kind = 'thick' then
    Segment(Canvas, X, Y, X + Width, Y, Thick * 2, Color, [])
  else if Copy(Kind, 1, 3) = 'dot' then
  begin
    if (Kind = 'dotted') or (Kind = 'dottedHeavy') then
      Segment(Canvas, X, Y, X + Width, Y, Thick, Color, [Thick, Thick * 1.5])
    else
      Segment(Canvas, X, Y, X + Width, Y, Thick, Color, [Thick * 5, Thick * 2, Thick,
        Thick * 2]);
  end
  else if Copy(Kind, 1, 4) = 'dash' then
    Segment(Canvas, X, Y, X + Width, Y, Thick, Color, [Thick * 4, Thick * 3])
  else if Copy(Kind, 1, 4) = 'wave' then
  begin
    Canvas.FillColor := clNone;
    Canvas.StrokeColor := Color;
    Canvas.StrokeWidth := Thick * 0.8;
    FPath.Clear;
    FPath.MoveTo(X, Y);
    At := X;
    Down := True;
    while At < X + Width do
    begin
      At := Min(X + Width, At + Size / 8);
      FPath.LineTo(At, Y + IfThen(Down, Size / 14, 0));
      Down := not Down;
    end;
    Canvas.DrawPath(FPath);
  end
  else
    Segment(Canvas, X, Y, X + Width, Y, Thick, Color, []);
end;

{ Text that is widened, stretched or in capitals is drawn letter by letter. }
procedure TWordPainter.DrawLetters(Canvas: TVectorCanvas; const Pen: TWordPen; X,
  Baseline: Double; const Text: string);
var
  At, Size: Integer;
  Letter, Large: string;
  Part: TWordPen;

  { Bold letters that the font does not have are drawn twice, close to each other. }
  procedure Letters(X: Double; const Text: string);
  begin
    Canvas.DrawText(X, Baseline, Text);
    if Pen.Bold and HasNoBold(Canvas.Font.Name) then
      Canvas.DrawText(X + Pen.Size / 32, Baseline, Text);
  end;

begin
  if (Pen.Spacing = 0) and (Pen.Stretch = 1) and not Pen.SmallCaps then
  begin
    SetWordFont(Canvas, Pen);
    if Pen.AllCaps then
      Letters(X, UTF8Encode(UnicodeUpperCase(UTF8Decode(Text))))
    else
      Letters(X, Text);
    Exit;
  end;
  At := 1;
  while At <= Length(Text) do
  begin
    Size := CharLength(Text, At);
    Letter := Copy(Text, At, Size);
    Part := Pen;
    Large := Letter;
    if Pen.AllCaps or Pen.SmallCaps then
      Large := UTF8Encode(UnicodeUpperCase(UTF8Decode(Letter)));
    if Pen.SmallCaps and (Large <> Letter) then
      Part.Size := Pen.Size * 0.8;
    SetWordFont(Canvas, Part);
    Letters(X, Large);
    X := X + FPages.Liner.WidthOf(Pen, Letter);
    Inc(At, Size);
  end;
end;

procedure TWordPainter.DrawBit(Canvas: TVectorCanvas; const Bit: TWordBit; const Pen: TWordPen;
  X, Baseline: Double);
const
  Leaders: array[TWordLeader] of string = ('', '.', '-', '_', '_', '·');
var
  Step, At: Double;
begin
  if Pen.Ground <> clNone then
  begin
    Canvas.FillColor := Pen.Ground;
    Canvas.StrokeColor := clNone;
    FPath.Clear;
    FPath.Rectangle(X, Baseline - Pen.Ascent, Bit.Width, Pen.Ascent + Pen.Descent);
    Canvas.DrawPath(FPath);
  end;
  if Bit.Kind = wkTab then
  begin
    if Bit.Leader <> wdNone then
    begin
      SetWordFont(Canvas, Pen);
      Step := FPages.Liner.WidthOf(Pen, Leaders[Bit.Leader]);
      { The dots of all lines are below each other. }
      if Step > 0.5 then
      begin
        At := Ceil((X + Step / 2) / Step) * Step;
        while At + Step <= X + Bit.Width - Step / 4 do
        begin
          Canvas.DrawText(At, Baseline, Leaders[Bit.Leader]);
          At := At + Step;
        end;
      end;
    end;
  end
  else if Bit.Text <> '' then
    DrawLetters(Canvas, Pen, X, Baseline - Pen.Lift, Bit.Text);
  if Pen.Underline <> '' then
    if (Pen.Underline <> 'words') or (Trim(Bit.Text) <> '') then
      DrawUnderline(Canvas, Pen.Underline, Pen.UnderlineColor, X, Baseline - Min(0, Pen.Lift),
        Bit.Width, Pen.Size);
  if Pen.DoubleStrike then
  begin
    Segment(Canvas, X, Baseline - Pen.Lift - Pen.Size * 0.24, X + Bit.Width, Baseline -
      Pen.Lift - Pen.Size * 0.24, Max(0.4, Pen.Size / 20), Pen.Color, []);
    Segment(Canvas, X, Baseline - Pen.Lift - Pen.Size * 0.36, X + Bit.Width, Baseline -
      Pen.Lift - Pen.Size * 0.36, Max(0.4, Pen.Size / 20), Pen.Color, []);
  end
  else if Pen.Strike then
    Segment(Canvas, X, Baseline - Pen.Lift - Pen.Size * 0.3, X + Bit.Width, Baseline -
      Pen.Lift - Pen.Size * 0.3, Max(0.4, Pen.Size / 18), Pen.Color, []);
  if Pen.Frame.IsDrawn then
  begin
    DrawRule(Canvas, Pen.Frame, X, Baseline - Pen.Ascent, Bit.Width, 0);
    DrawRule(Canvas, Pen.Frame, X, Baseline + Pen.Descent, Bit.Width, 0);
    DrawRule(Canvas, Pen.Frame, X, Baseline - Pen.Ascent, 0, Pen.Ascent + Pen.Descent);
    DrawRule(Canvas, Pen.Frame, X + Bit.Width, Baseline - Pen.Ascent, 0, Pen.Ascent +
      Pen.Descent);
  end;
  if (Pen.Emphasis <> '') and (Pen.Emphasis <> 'none') and (Trim(Bit.Text) <> '') then
  begin
    Canvas.FillColor := Pen.Color;
    Canvas.StrokeColor := clNone;
    Step := Bit.Width / Max(1, LettersOf(Bit.Text));
    At := X + Step / 2;
    FPath.Clear;
    while At < X + Bit.Width do
    begin
      FPath.Ellipse(At - Pen.Size / 14, Baseline - Pen.Size * 1.02, Pen.Size / 7,
        Pen.Size / 7);
      At := At + Step;
    end;
    Canvas.DrawPath(FPath);
  end;
end;

procedure TWordPainter.DrawLine(Canvas: TVectorCanvas; const Item: TWordItem);
var
  Bit: TWordBit;
  Baseline: Double;
begin
  if (Typing.Text <> '') and (Item.Story = Typing.Story) and (Item.Para = Typing.Place.Para) and
    (Item.Layout.LineOf(Typing.Place.Offset) = Item.Line) then
  begin
    DrawTyping(Canvas, Item);
    Exit;
  end;
  Baseline := Item.Y + Item.Layout.Lines[Item.Line].Baseline;
  for Bit in Item.Layout.Lines[Item.Line].Bits do
    if Bit.Drawing = nil then
      DrawBit(Canvas, Bit, Item.Layout.Pens[Bit.Pen], Item.X + Bit.X, Baseline);
end;

{ What is behind the place moves to the right. }
procedure TWordPainter.DrawTyping(Canvas: TVectorCanvas; const Item: TWordItem);
var
  Bit, Part: TWordBit;
  Pen: TWordPen;
  At, Baseline, Wide: Double;
  Cut: Integer;
begin
  Baseline := Item.Y + Item.Layout.Lines[Item.Line].Baseline;
  Cut := Typing.Place.Offset;
  At := FPages.Liner.XOf(Item.Layout, Item.Line, Cut);
  Pen := FPages.Liner.PenOf(FPages.Document.CaretLook, True);
  Wide := FPages.Liner.WidthOf(Pen, Typing.Text);
  for Bit in Item.Layout.Lines[Item.Line].Bits do
  begin
    if Bit.Drawing <> nil then Continue;
    Part := Bit;
    if (Bit.Piece < 0) or (Bit.First + Bit.Size <= Cut) then
      DrawBit(Canvas, Bit, Item.Layout.Pens[Bit.Pen], Item.X + Bit.X, Baseline)
    else if (Bit.First >= Cut) or (Length(Bit.Text) <> Bit.Size) then
      DrawBit(Canvas, Bit, Item.Layout.Pens[Bit.Pen], Item.X + Bit.X + Wide, Baseline)
    else
    begin
      Part.Text := Copy(Bit.Text, 1, Cut - Bit.First);
      Part.Width := At - Bit.X;
      DrawBit(Canvas, Part, Item.Layout.Pens[Bit.Pen], Item.X + Bit.X, Baseline);
      Part.Text := Copy(Bit.Text, Cut - Bit.First + 1, MaxInt);
      Part.Width := Bit.Width - Part.Width;
      DrawBit(Canvas, Part, Item.Layout.Pens[Bit.Pen], Item.X + At + Wide, Baseline);
    end;
  end;
  DrawLetters(Canvas, Pen, Item.X + At, Baseline, Typing.Text);
  DrawUnderline(Canvas, 'single', Pen.Color, Item.X + At, Baseline, Wide, Pen.Size);
end;

{ Lighter and darker as HSL has it }
procedure ChangeLight(var Color: TColor; Factor, Shift: Double);
var
  R, G, B, Brightest, Darkest, H, S, L, D: Double;

  function Part(P, Q, T: Double): Double;
  begin
    if T < 0 then
      T := T + 1;
    if T > 1 then
      T := T - 1;
    if T < 1 / 6 then
      Result := P + (Q - P) * 6 * T
    else if T < 1 / 2 then
      Result := Q
    else if T < 2 / 3 then
      Result := P + (Q - P) * (2 / 3 - T) * 6
    else
      Result := P;
  end;

  function ToByte(Value: Double): Integer;
  begin
    Result := EnsureRange(Round(Value * 255), 0, 255);
  end;

begin
  R := (Color and $FF) / 255;
  G := (Color shr 8 and $FF) / 255;
  B := (Color shr 16 and $FF) / 255;
  Brightest := Max(R, Max(G, B));
  Darkest := Min(R, Min(G, B));
  L := (Brightest + Darkest) / 2;
  D := Brightest - Darkest;
  H := 0;
  S := 0;
  if D > 0 then
  begin
    if L > 0.5 then
      S := D / (2 - Brightest - Darkest)
    else
      S := D / (Brightest + Darkest);
    if Brightest = R then
      H := (G - B) / D + 6 * Ord(G < B)
    else if Brightest = G then
      H := (B - R) / D + 2
    else
      H := (R - G) / D + 4;
    H := H / 6;
  end;
  L := EnsureRange(L * Factor + Shift, 0, 1);
  if S = 0 then
  begin
    Color := RGB(ToByte(L), ToByte(L), ToByte(L));
    Exit;
  end;
  if L < 0.5 then
    Brightest := L * (1 + S)
  else
    Brightest := L + S - L * S;
  Darkest := 2 * L - Brightest;
  Color := RGB(ToByte(Part(Darkest, Brightest, H + 1 / 3)), ToByte(Part(Darkest, Brightest, H)),
    ToByte(Part(Darkest, Brightest, H - 1 / 3)));
end;

function TWordPainter.ShapeColor(Node: TXmlNode; out Color: TColor): Boolean;
const
  Names: array[0..15, 0..1] of string = (('tx1', 'dark1'), ('bg1', 'light1'),
    ('tx2', 'dark2'), ('bg2', 'light2'), ('dk1', 'dark1'), ('lt1', 'light1'), ('dk2', 'dark2'),
    ('lt2', 'light2'), ('accent1', 'accent1'), ('accent2', 'accent2'), ('accent3', 'accent3'),
    ('accent4', 'accent4'), ('accent5', 'accent5'), ('accent6', 'accent6'),
    ('hlink', 'hyperlink'), ('folHlink', 'followedHyperlink'));
var
  Item, Change: TXmlNode;
  Name, Text: string;
  I: Integer;
  Value: Double;
begin
  Result := False;
  Color := clNone;
  if Node = nil then Exit;
  for Item in Node.Items do
  begin
    if Item.Kind <> xnElement then Continue;
    Text := '';
    if Item.Name = 'a:srgbClr' then
      Text := Item.Attribute('val')
    else if Item.Name = 'a:sysClr' then
      Text := Item.Attribute('lastClr')
    else if Item.Name = 'a:prstClr' then
    begin
      if Item.Attribute('val') = 'white' then
        Text := 'FFFFFF'
      else
        Text := '000000';
    end
    else if Item.Name = 'a:schemeClr' then
    begin
      Name := Item.Attribute('val');
      for I := 0 to High(Names) do
        if Names[I, 0] = Name then
          Text := FPages.Document.Styles.Theme.Color(Names[I, 1], '', '');
    end;
    Color := WordColor(Text, clNone);
    if Color = clNone then Continue;
    Result := True;
    for Change in Item.Items do
    begin
      if Change.Kind <> xnElement then Continue;
      Value := WholeOf(Change.Attribute('val'), 0) / 100000;
      if Change.Name = 'a:lumMod' then
        ChangeLight(Color, Value, 0)
      else if Change.Name = 'a:lumOff' then
        ChangeLight(Color, 1, Value)
      else if Change.Name = 'a:shade' then
        Color := MixColor(clBlack, Color, Value)
      else if Change.Name = 'a:tint' then
        Color := MixColor(clWhite, Color, Value)
      else if Change.Name = 'a:alpha' then
        Color := MixColor(clWhite, Color, Value);
    end;
    Exit;
  end;
end;

procedure TWordPainter.DrawShape(Canvas: TVectorCanvas; const Item: TWordItem;
  Shape: TWordShape);
var
  X, Y, W, H: Double;
  Picture: TPicture;
  Fill, Line: TColor;
  Part: string;
begin
  X := Item.X + Shape.X;
  Y := Item.Y + Shape.Y;
  W := Shape.Width;
  H := Shape.Height;
  if (W <= 0) and (H <= 0) then Exit;
  Fill := clNone;
  Line := clNone;
  if not ShapeColor(Shape.Fill, Fill) then
    Fill := WordColor(Shape.FillText, clNone);
  if not ShapeColor(Shape.Line, Line) then
    Line := WordColor(Shape.LineText, clNone);
  if Shape.LineWidth <= 0 then
    Line := clNone;
  if Shape.Picture <> '' then
  begin
    Part := FPages.Document.Package.MainName;
    if (Item.Story <> nil) and (Item.Story.PartName <> '') then
      Part := Item.Story.PartName;
    Picture := FindPicture(Part, Shape);
    if Picture <> nil then
    begin
      Canvas.DrawGraphic(X, Y, W, H, Picture.Graphic);
      if Line = clNone then Exit;
      Fill := clNone;
    end
    else
    begin
      { A frame with a cross, for one that cannot be shown }
      Canvas.FillColor := clNone;
      Canvas.StrokeColor := RGB(200, 200, 200);
      Canvas.StrokeWidth := 0.75;
      FPath.Clear;
      FPath.Rectangle(X, Y, W, H);
      FPath.MoveTo(X, Y);
      FPath.LineTo(X + W, Y + H);
      FPath.MoveTo(X + W, Y);
      FPath.LineTo(X, Y + H);
      Canvas.DrawPath(FPath);
      Exit;
    end;
  end;
  if (Fill = clNone) and (Line = clNone) then Exit;
  Canvas.FillColor := Fill;
  Canvas.StrokeColor := Line;
  Canvas.StrokeWidth := Shape.LineWidth;
  FPath.Clear;
  if Shape.Geometry = 'ellipse' then
    FPath.Ellipse(X, Y, W, H)
  else if (Shape.Geometry = 'roundRect') or (Shape.Geometry = 'flowChartAlternateProcess') then
    FPath.RoundRect(X, Y, W, H, Min(W, H) / 6)
  else if (Shape.Geometry = 'line') or (Copy(Shape.Geometry, 1, 17) = 'straightConnector') then
  begin
    FPath.MoveTo(X, Y);
    FPath.LineTo(X + W, Y + H);
  end
  else if (Shape.Geometry = 'triangle') or (Shape.Geometry = 'rtTriangle') then
  begin
    FPath.MoveTo(X + W / 2 * Ord(Shape.Geometry = 'triangle'), Y);
    FPath.LineTo(X + W, Y + H);
    FPath.LineTo(X, Y + H);
    FPath.Close;
  end
  else if (Shape.Geometry = 'diamond') or (Shape.Geometry = 'flowChartDecision') then
  begin
    FPath.MoveTo(X + W / 2, Y);
    FPath.LineTo(X + W, Y + H / 2);
    FPath.LineTo(X + W / 2, Y + H);
    FPath.LineTo(X, Y + H / 2);
    FPath.Close;
  end
  else if Shape.Geometry = 'rightArrow' then
  begin
    FPath.MoveTo(X, Y + H / 4);
    FPath.LineTo(X + Max(0, W - H / 2), Y + H / 4);
    FPath.LineTo(X + Max(0, W - H / 2), Y);
    FPath.LineTo(X + W, Y + H / 2);
    FPath.LineTo(X + Max(0, W - H / 2), Y + H);
    FPath.LineTo(X + Max(0, W - H / 2), Y + H * 3 / 4);
    FPath.LineTo(X, Y + H * 3 / 4);
    FPath.Close;
  end
  else
    FPath.Rectangle(X, Y, W, H);
  Canvas.DrawPath(FPath);
end;

procedure TWordPainter.DrawDrawing(Canvas: TVectorCanvas; const Item: TWordItem);
var
  I: Integer;
  Text: string;
begin
  for I := 0 to Item.Drawing.Count - 1 do
    DrawShape(Canvas, Item, Item.Drawing[I]);
  if (Item.Drawing.What = '') or (Item.Width < 4) or (Item.Height < 4) then Exit;
  { A frame with a word for what is kept in the file but not drawn }
  Canvas.FillColor := UiSubtle;
  Canvas.StrokeColor := UiBorderStrong;
  Canvas.StrokeWidth := 0.75;
  FPath.Clear;
  FPath.RoundRect(Item.X, Item.Y, Item.Width, Item.Height, 3);
  Canvas.DrawPath(FPath);
  Text := '개체';
  if Item.Drawing.What = 'chart' then
    Text := '차트'
  else if Item.Drawing.What = 'diagram' then
    Text := '스마트아트'
  else if Item.Drawing.What = 'picture' then
    Text := '그림';
  Canvas.Font.Name := DefaultFontName;
  Canvas.Font.Style := [];
  Canvas.FontSize := Min(9, Item.Height * 0.6);
  Canvas.Font.Color := UiTertiary;
  Canvas.DrawText(Item.X + (Item.Width - Canvas.TextWidth(Text)) / 2, Item.Y +
    Item.Height / 2 + 3, Text);
end;

procedure TWordPainter.DrawList(Canvas: TVectorCanvas; List: TWordItemList;
  HasSelection: Boolean);
var
  I: Integer;

  procedure DrawFill(const Item: TWordItem);
  begin
    Canvas.FillColor := Item.Color;
    Canvas.StrokeColor := clNone;
    FPath.Clear;
    FPath.Rectangle(Item.X, Item.Y, Item.Width, Item.Height);
    Canvas.DrawPath(FPath);
  end;

  procedure DrawSelection;
  var
    I: Integer;
  begin
    FPath.Clear;
    for I := 0 to High(FAreas) do
      FPath.Rectangle(FAreas[I].X, FAreas[I].Y, FAreas[I].Width, FAreas[I].Height);
    Canvas.FillColor := SelectionColor;
    Canvas.StrokeColor := clNone;
    Canvas.DrawPath(FPath);
    HasSelection := False;
  end;

  procedure DrawItems(InFront: Boolean);
  var
    I: Integer;
    Item: TWordItem;
  begin
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      if Item.IsInFront <> InFront then Continue;
      case Item.Kind of
        wiFill:
          if InFront then
            DrawFill(Item);
        wiRule: DrawRule(Canvas, Item.Border, Item.X, Item.Y, Item.Width, Item.Height);
        wiLine:
          begin
            { Below the first line of the selected text, but above a shape that it is in }
            if HasSelection and (Item.Story = FPages.Document.Story) then
              DrawSelection;
            DrawLine(Canvas, Item);
          end;
        wiDrawing:
          if not Item.IsBehind then
            DrawDrawing(Canvas, Item);
      end;
    end;
  end;

begin
  HasSelection := HasSelection and (FAreas <> nil);
  for I := 0 to List.Count - 1 do
    if List[I].IsBehind then
      DrawDrawing(Canvas, List[I]);
  for I := 0 to List.Count - 1 do
    if (List[I].Kind = wiFill) and not List[I].IsInFront then
      DrawFill(List[I]);
  if FShowsGridlines then
  begin
    FPath.Clear;
    for I := 0 to List.Count - 1 do
      if List[I].Kind = wiCell then
        FPath.Rectangle(List[I].X, List[I].Y, List[I].Width, List[I].Height);
    Canvas.FillColor := clNone;
    Canvas.StrokeColor := GridColor;
    Canvas.StrokeWidth := 0.5;
    Canvas.SetDash([2, 2]);
    Canvas.DrawPath(FPath);
    Canvas.SetDash([]);
  end;
  DrawItems(False);
  DrawItems(True);
end;

procedure TWordPainter.DrawPageBorders(Canvas: TVectorCanvas; Page: TWordPage);
var
  Section: TWordSection;
  Left, Top, Right, Bottom: Double;
  Side: TWordSide;
  Any: Boolean;

  function Edge(Side: TWordSide; FromText, FromPage: Double): Double;
  begin
    if Section.BordersFromText then
      Result := FromText
    else
      Result := FromPage;
  end;

begin
  Section := FPages.Document.Sections[Page.Section];
  Any := False;
  for Side := wsTop to wsRight do
    Any := Any or Section.Borders[Side].IsDrawn;
  if not Any then Exit;
  Left := Edge(wsLeft, Page.Left - Section.Borders[wsLeft].Space, Section.Borders[wsLeft].Space);
  Top := Edge(wsTop, Page.BodyTop - Section.Borders[wsTop].Space, Section.Borders[wsTop].Space);
  Right := Edge(wsRight, Page.Right + Section.Borders[wsRight].Space, Page.Width -
    Section.Borders[wsRight].Space);
  Bottom := Edge(wsBottom, Page.BodyBottom + Section.Borders[wsBottom].Space, Page.Height -
    Section.Borders[wsBottom].Space);
  DrawRule(Canvas, Section.Borders[wsTop], Left, Top, Right - Left, 0);
  DrawRule(Canvas, Section.Borders[wsBottom], Left, Bottom, Right - Left, 0);
  DrawRule(Canvas, Section.Borders[wsLeft], Left, Top, 0, Bottom - Top);
  DrawRule(Canvas, Section.Borders[wsRight], Right, Top, 0, Bottom - Top);
end;

type
  { Everything on it is lighter. }
  TFadedCanvas = class(TVectorCanvas)
  private
    FInner: TVectorCanvas;
    procedure Take;
  public
    procedure DrawPath(Path: TVectorPath); override;
    procedure DrawText(X, Y: Double; const Text: string); override;
    procedure DrawGraphic(X, Y, Width, Height: Double; Graphic: TGraphic); override;
  end;

function Faded(Color: TColor): TColor;
begin
  Result := Color;
  if Color <> clNone then
    Result := MixColor(ColorToRGB(Color), clWhite, 0.45);
end;

procedure TFadedCanvas.Take;
begin
  FInner.FillColor := Faded(FillColor);
  FInner.StrokeColor := Faded(StrokeColor);
  FInner.StrokeWidth := StrokeWidth;
  FInner.Font := Font;
  FInner.FontSize := FontSize;
end;


procedure TFadedCanvas.DrawPath(Path: TVectorPath);
begin
  Take;
  FInner.DrawPath(Path);
end;

procedure TFadedCanvas.DrawText(X, Y: Double; const Text: string);
begin
  Take;
  FInner.Font.Color := Faded(Font.Color);
  FInner.DrawText(X, Y, Text);
end;

procedure TFadedCanvas.DrawGraphic(X, Y, Width, Height: Double; Graphic: TGraphic);
begin
  FInner.DrawGraphic(X, Y, Width, Height, Graphic);
end;

procedure TWordPainter.DrawPage(Canvas: TVectorCanvas; Index: Integer; FadesHead,
  FadesBody: Boolean);
var
  Faded: TFadedCanvas;
  IsHead: Boolean;

  procedure Draw(List: TWordItemList; Fades, HasSelection: Boolean);
  begin
    if Fades then
      DrawList(Faded, List, HasSelection)
    else
      DrawList(Canvas, List, HasSelection);
  end;

begin
  FAreas := nil;
  if SelectionColor <> clNone then
    FAreas := FPages.SelectionAreas(Index);
  IsHead := FPages.Document.Story.Kind in [wtHeader, wtFooter];
  Faded := TFadedCanvas.Create(nil);
  try
    Faded.FInner := Canvas;
    Draw(FPages.HeadItems(Index), FadesHead, IsHead);
    DrawPageBorders(Canvas, FPages[Index]);
    Draw(FPages[Index].Items, FadesBody, not IsHead);
  finally
    Faded.Free;
  end;
end;

end.
