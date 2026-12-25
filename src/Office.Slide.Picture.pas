{ Draws the slides of a document: for the view, the row of small slides, the printer and files. }
unit Office.Slide.Picture;

{$mode objfpc}{$H+}

interface

uses
  Classes, SysUtils, Contnrs, Vcl.Graphics, Vcl.VectorGraphics, Office.Drawio.Xml,
  Office.Slide.Theme, Office.Slide.Reader,
  Office.Slide.Text, Office.Slide.Scene, Office.Slide.Document, Office.Slide.Canvas,
  Office.Slide.Paint, Office.Slide.Chart;

type
  { The widths of the letters on this computer }
  TScreenMetrics = class(TSlideMetrics)
  private
    FCanvas: TVectorCanvas;
    { By the font and the text, for the size 100 }
    FWidths: TFPDataHashTable;
  public
    constructor Create;
    destructor Destroy; override;
    function Measure(const Text: string; const Style: TLetterStyle): Double; override;
    procedure Heights(const Style: TLetterStyle; out Ascent, Descent: Double); override;
  end;

  TSlideDrawer = class
  private
    FDocument: TSlideDocument;
    FMetrics: TSlideMetrics;
    FPictures: TSlidePictures;
    FPainter: TSlidePainter;
    { By the names of their parts. One that cannot be drawn is nil. }
    FCharts: TStringList;
    FPage: TSlidePage;
    function DrawChart(Painter: TSlidePainter; Canvas: TSlideCanvas; Node: TSceneNode): Boolean;
  public
    { Both stay with the caller. }
    constructor Create(ADocument: TSlideDocument; AMetrics: TSlideMetrics);
    destructor Destroy; override;
    { Belongs to the caller }
    function SceneOf(Index: Integer; OnBody: TBodyEvent = nil): TScene;
    { Pixels at 96 to the inch are the units. }
    procedure DrawScene(Canvas: TSlideCanvas; Scene: TScene; Index: Integer);
    procedure DrawSlide(Canvas: TSlideCanvas; Index: Integer);
    { The same on a canvas of the VCL, as large as it says }
    procedure DrawTo(Canvas: TCanvas; Index: Integer; X, Y, Width: Double);
    { The slide as a file in the SVG format }
    function SvgOf(Index: Integer): string;
    property Document: TSlideDocument read FDocument;
    property Pictures: TSlidePictures read FPictures;
    property Painter: TSlidePainter read FPainter;
  end;

{ The best canvas for slides that there is on this system. Drawing is on the same canvas, or on none
  of the screen when Canvas is nil. }
function NewSlideCanvas(Canvas: TCanvas; Drawing: TVectorCanvas): TSlideCanvas;

implementation

uses
  Office.Word.Fonts, Office.Slide.MacCanvas;

function NewSlideCanvas(Canvas: TCanvas; Drawing: TVectorCanvas): TSlideCanvas;
begin
  Result := nil;
  if Canvas <> nil then
    Result := CreateSystemCanvas(Canvas);
  if Result = nil then
    Result := TPlainSlideCanvas.Create(Drawing);
end;

{ TScreenMetrics }

constructor TScreenMetrics.Create;
begin
  inherited;
  FCanvas := TVectorCanvas.Create(nil);
  FCanvas.FontSize := 100;
  FWidths := TFPDataHashTable.Create;
end;

destructor TScreenMetrics.Destroy;
begin
  FWidths.Free;
  FCanvas.Free;
  inherited;
end;

function TScreenMetrics.Measure(const Text: string; const Style: TLetterStyle): Double;
var
  Drawn: TLetterStyle;
  Key: string;
  Found: THTCustomNode;
begin
  if Text = '' then Exit(0);
  Drawn := DrawnStyle(Style, Text);
  Key := Chr(Ord('0') + Ord(Drawn.Bold) + 2 * Ord(Drawn.Italic)) + Drawn.Font + #1 + Text;
  { The table has pointers, which hold thousandths. }
  Found := FWidths.Find(Key);
  if Found <> nil then
    Exit(PtrInt(THTDataNode(Found).Data) / 100000 * Style.Size);
  FCanvas.Font.Name := Drawn.Font;
  FCanvas.Font.Style := [];
  if Drawn.Bold then
    FCanvas.Font.Style := FCanvas.Font.Style + [fsBold];
  if Drawn.Italic then
    FCanvas.Font.Style := FCanvas.Font.Style + [fsItalic];
  Result := FCanvas.TextWidth(Text);
  if FWidths.Count > 20000 then
    FWidths.Clear;
  FWidths.Add(Key, Pointer(PtrInt(Round(Result * 1000))));
  Result := Result / 100 * Style.Size;
end;

procedure TScreenMetrics.Heights(const Style: TLetterStyle; out Ascent, Descent: Double);
begin
  Descent := WordDescent(Style.Font) * Style.Size;
  Ascent := WordLineFactor(Style.Font) * Style.Size - Descent;
end;

{ TSlideDrawer }

constructor TSlideDrawer.Create(ADocument: TSlideDocument; AMetrics: TSlideMetrics);
begin
  inherited Create;
  FDocument := ADocument;
  FMetrics := AMetrics;
  FPictures := TSlidePictures.Create(@ADocument.Media, @ADocument.MediaMark);
  FPainter := TSlidePainter.Create(FPictures, FMetrics);
  FPainter.OnChart := @DrawChart;
  FCharts := TStringList.Create;
  FCharts.OwnsObjects := True;
end;

destructor TSlideDrawer.Destroy;
begin
  FCharts.Free;
  FPainter.Free;
  FPictures.Free;
  inherited;
end;

function TSlideDrawer.DrawChart(Painter: TSlidePainter; Canvas: TSlideCanvas;
  Node: TSceneNode): Boolean;
var
  Key: string;
  Index: Integer;
  Chart: TSlideChart;
  Root: TXmlNode;
begin
  { The colors come from the theme of the slide. }
  Key := FPage.Theme.PartName + '|' + Node.Item.ChartPart;
  Index := FCharts.IndexOf(Key);
  if Index < 0 then
  begin
    Chart := nil;
    try
      Root := FDocument.Package.Root(Node.Item.ChartPart);
      if Root <> nil then
        Chart := TSlideChart.Create(Root, FPage.Theme, Node.Item.ChartPart);
    except
      { A frame with a name takes its place. }
      on E: Exception do
        Chart := nil;
    end;
    Index := FCharts.AddObject(Key, Chart);
  end;
  Chart := TSlideChart(FCharts.Objects[Index]);
  Result := Chart <> nil;
  if Result then
    Chart.Draw(Painter, Canvas, Node.Box.W, Node.Box.H);
end;

function TSlideDrawer.SceneOf(Index: Integer; OnBody: TBodyEvent): TScene;
var
  Page: TSlidePage;
begin
  Page := FDocument[Index];
  Result := TScene.Create(EmuToPixels(FDocument.Width), EmuToPixels(FDocument.Height), Page.Back,
    FMetrics, @FPictures.AspectOf);
  try
    Result.Add(Page.Decorations, True);
    Result.OnBody := OnBody;
    Result.Add(Page.Items, False);
  except
    Result.Free;
    raise;
  end;
end;

procedure TSlideDrawer.DrawScene(Canvas: TSlideCanvas; Scene: TScene; Index: Integer);
begin
  FPage := FDocument[Index];
  FPainter.DrawScene(Canvas, Scene);
end;

procedure TSlideDrawer.DrawSlide(Canvas: TSlideCanvas; Index: Integer);
var
  Scene: TScene;
begin
  Scene := SceneOf(Index);
  try
    DrawScene(Canvas, Scene, Index);
  finally
    Scene.Free;
  end;
end;

procedure TSlideDrawer.DrawTo(Canvas: TCanvas; Index: Integer; X, Y, Width: Double);
var
  Drawing: TVectorCanvas;
  Target: TSlideCanvas;
  Scale: Double;
begin
  Drawing := TVectorCanvas.Create(Canvas);
  Target := NewSlideCanvas(Canvas, Drawing);
  try
    Scale := Width / EmuToPixels(FDocument.Width);
    Target.Save;
    Target.Move(X, Y);
    Target.Stretch(Scale, Scale);
    DrawSlide(Target, Index);
    Target.Restore;
  finally
    Target.Free;
    Drawing.Free;
  end;
end;

function TSlideDrawer.SvgOf(Index: Integer): string;
var
  Canvas: TSvgSlideCanvas;
begin
  Canvas := TSvgSlideCanvas.Create(EmuToPixels(FDocument.Width), EmuToPixels(FDocument.Height));
  try
    DrawSlide(Canvas, Index);
    Result := Canvas.Content;
  finally
    Canvas.Free;
  end;
end;

end.
