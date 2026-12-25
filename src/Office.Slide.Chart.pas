{ The charts of presentations: columns, bars, lines, areas, pies, rings, points, bubbles and nets.
  They are only shown, from the numbers that the file keeps with the chart. The numbers of the
  axes are chosen as PowerPoint chooses them. Charts with depth are drawn flat. }
unit Office.Slide.Chart;

{$mode objfpc}{$H+}

interface

uses
  Classes, SysUtils, Math, Office.Drawio.Xml, Office.Slide.Shapes, Office.Slide.Theme,
  Office.Slide.Reader, Office.Slide.Text, Office.Slide.Scene, Office.Slide.Canvas,
  Office.Slide.Paint;

type
  TChartKind = (ckBar, ckLine, ckArea, ckPie, ckScatter, ckBubble, ckRadar);

  TChartLabels = record
    Value, Percent, Category, Series: Boolean;
    Format: string;
    { Points. 0 when nothing is said. }
    Size: Double;
    Color: TSlideColor;
  end;

  TChartSeries = record
    Kind: TChartKind;
    Name: string;
    { Unset where there is no number }
    Values, Across, Sizes: TDoubles;
    Fill: TSlideFill;
    Stroke: TSlideStroke;
    PointFills: array of TSlideFill;
    { Its number, by which it gets a color of the theme }
    Number: Integer;
    { It belongs to the axis on the other side. }
    IsSecond: Boolean;
    HasMarks: Boolean;
    Smooth: Boolean;
    Labels: TChartLabels;
    Format: string;
  end;

  TChartAxis = record
    Id: string;
    Given, Hidden, HasNoLabels, HasGrid, HasNoLine, Reversed: Boolean;
    Low, High, Step: Double;
    GridColor, LineColor, Color: TSlideColor;
    { Points }
    Size: Double;
    Bold: Boolean;
    Title, Format: string;
    { It lies at the right or at the top. }
    IsFar: Boolean;
  end;

  TChartScale = record
    Low, High: Double;
    Ticks: TDoubles;
  end;

  TChartArea = record
    X, Y, W, H: Double;
  end;

  TSlideChart = class
  private
    FTheme: TSlideTheme;
    FPart: string;
    FPainter: TSlidePainter;
    FCanvas: TSlideCanvas;
    procedure ReadSeries(Node: TXmlNode; Kind: TChartKind; Plot: TXmlNode);
    procedure ReadAxis(Node: TXmlNode);
    function ReadLabels(Node: TXmlNode; const Base: TChartLabels): TChartLabels;
    function LegendSize(Size: Double; out Names: TStringList): Double;
    procedure DrawLegend(const Room: TChartArea; Names: TStringList; Size: Double);
    procedure DrawPies(const Room: TChartArea);
    procedure DrawPlot(Room: TChartArea);
    procedure DrawPoints(Room: TChartArea);
    procedure DrawNet(Room: TChartArea);
    function ColorOf(Series, Point: Integer): TSlideColor;
    function FillOf(Series, Point: Integer): TSlideFill;
    procedure Rule(X1, Y1, X2, Y2: Double; Color: TSlideColor; Width: Double = 1);
    procedure Mark(X, Y, Radius: Double; Color: TSlideColor);
    procedure Letters(const Text: string; X, Middle, Size: Double; Color: TSlideColor;
      Align: Integer = -1; Bold: Boolean = False);
    procedure UpLetters(const Text: string; Middle, Y, Size: Double; Color: TSlideColor;
      Bold: Boolean);
    function WidthOf(const Text: string; Size: Double; Bold: Boolean = False): Double;
    function Shortened(const Text: string; Room, Size: Double; Bold: Boolean): string;
    function Wrapped(const Text: string; Room, Size: Double; Bold: Boolean): TStringArray;
    function LabelOf(Series, Point: Integer; Total: Double): string;
    function LineOf(Series: Integer): TSlidePen;
    function MarkColor(Series: Integer): TSlideColor;
    function LabelColor(Series: Integer): TSlideColor;
    { Its numbers are put on top of those of the series before it. }
    function Stacks(Series: Integer): Boolean;
  public
    Series: array of TChartSeries;
    Categories: TStringList;
    Title: string;
    { Points }
    TitleSize, TextSize: Double;
    TitleBold: Boolean;
    TitleColor, TextColor: TSlideColor;
    Font: string;
    { t, b, l, r, tr, or empty for none }
    Legend: string;
    LegendTextSize: Double;
    IsHorizontal, IsStacked, IsPercent: Boolean;
    { Percent of the width of a bar }
    Gap, Overlap: Double;
    { Percent of a ring that is empty, and degrees }
    Hole, StartAngle: Double;
    VaryColors, IsFilledNet: Boolean;
    Category, Value, SecondValue: TChartAxis;
    Back, PlotBack: TSlideFill;
    Border: TSlideStroke;
    { Raises ESlideFile for a kind that is not known. The theme is copied. }
    constructor Create(Root: TXmlNode; ATheme: TSlideTheme; const APart: string);
    destructor Destroy; override;
    procedure Draw(Painter: TSlidePainter; Canvas: TSlideCanvas; W, H: Double);
  end;

{ The numbers along an axis, from the smallest and the largest number that is shown. Unset lets
  the axis choose its end. MaxCount is how many steps there is room for. }
function ChartScale(Low, High, FixedLow, FixedHigh, Step: Double; MaxCount: Integer): TChartScale;
function ChartNumber(Value: Double; const Format: string): string;

implementation

uses
  Office.Sheet.Types, Office.Sheet.NumberFormat;

{ Numbers }

function ChartNumber(Value: Double; const Format: string): string;
const
  Billion: Double = 1E9;
var
  Cell: TSheetValue;
begin
  { A plain 1E9 is a single number to the compiler, and so would be the result. }
  Value := Round(Value * Billion) / Billion;
  if (Format = '') or (Format = 'General') then
    Exit(GeneralText(Value));
  Cell := NumberValue(Value);
  Result := Trim(FormatSheetValue(Cell, Format).Text);
end;

function NextStep(Step: Double): Double;
var
  Power: Double;
begin
  Power := IntPower(10, Floor(Log10(Max(Step, 1E-12)) + 1E-9));
  Step := Step / Power;
  if Step < 1.5 then
    Result := 2 * Power
  else if Step < 3.5 then
    Result := 5 * Power
  else
    Result := 10 * Power;
end;

function ChartScale(Low, High, FixedLow, FixedHigh, Step: Double; MaxCount: Integer): TChartScale;
var
  LowEnd, HighEnd, Span, Power, At: Double;
  Count: Integer;
begin
  Result := Default(TChartScale);
  if FixedLow <> Unset then
    Low := FixedLow
  else
    Low := Min(Low, 0);
  if FixedHigh <> Unset then
    High := FixedHigh;
  if High <= Low then
    High := Low + 1;
  { Ends that are not fixed leave some room behind the last number. }
  Span := High - Low;
  LowEnd := Low;
  HighEnd := High;
  if (FixedHigh = Unset) and (High > 0) then
    HighEnd := High + Span * 0.05;
  if (FixedLow = Unset) and (Low < 0) then
    LowEnd := Low - Span * 0.05;
  if (Step <= 0) or ((HighEnd - LowEnd) / Step > 200) then
  begin
    Power := IntPower(10, Floor(Log10(Max(HighEnd - LowEnd, 1E-12))));
    if (HighEnd - LowEnd) / Power >= 5 then
      Step := Power
    else if (HighEnd - LowEnd) / Power >= 2 then
      Step := Power / 2
    else
      Step := Power / 5;
    while Ceil((HighEnd - LowEnd) / Step - 1E-9) > MaxCount do
      Step := NextStep(Step);
  end;
  if FixedLow = Unset then
    Low := Floor(LowEnd / Step + 1E-9) * Step;
  if FixedHigh = Unset then
    High := Ceil(HighEnd / Step - 1E-9) * Step;
  Result.Low := Low;
  Result.High := High;
  Count := 0;
  At := Low;
  while (At <= High + Step * 1E-6) and (Count < 400) do
  begin
    SetLength(Result.Ticks, Count + 1);
    Result.Ticks[Count] := At;
    Inc(Count);
    At := Low + Count * Step;
  end;
end;

{ Reading }

function ValOf(Node: TXmlNode; const Path: string; const Default: string = ''): string;
begin
  Node := NodeAt(Node, Path);
  Result := Default;
  if Node <> nil then
    Result := Node.Attribute('val', Default);
end;

function IsOn(Node: TXmlNode; const Path: string; Default: Boolean = False): Boolean;
begin
  Node := NodeAt(Node, Path);
  if Node = nil then Exit(Default);
  Result := IsTrue(Node.Attribute('val', '1'));
end;

function NumberOf(const Text: string; Default: Double): Double;
var
  Code: Integer;
begin
  Val(Trim(Text), Result, Code);
  if (Code <> 0) or IsNan(Result) or IsInfinite(Result) or (Abs(Result) > 1E200) then
    Result := Default;
end;

{ The points of a c:cat, c:val and the like, with empty ones where a number is missing }
function ReadPoints(Node: TXmlNode; out Format: string): TStringList;
const
  MaxPoints = 20000;
var
  Cache, Point: TXmlNode;
  Count, At, I: Integer;
begin
  Result := TStringList.Create;
  Format := '';
  if Node = nil then Exit;
  Cache := nil;
  for I := 0 to High(Node.Items) do
    case Node.Items[I].Name of
      'c:strRef': Cache := Node.Items[I].Child('c:strCache');
      'c:numRef': Cache := Node.Items[I].Child('c:numCache');
      'c:strLit', 'c:numLit': Cache := Node.Items[I];
      'c:multiLvlStrRef': Cache := NodeAt(Node.Items[I], 'c:multiLvlStrCache/c:lvl');
    end;
  if Cache = nil then Exit;
  if Cache.Child('c:formatCode') <> nil then
    Format := LettersOf(Cache.Child('c:formatCode'));
  if Format = 'General' then
    Format := '';
  Count := EnsureRange(StrToIntDef(ValOf(Cache, 'c:ptCount'), 0), 0, MaxPoints);
  while Result.Count < Count do
    Result.Add('');
  for I := 0 to High(Cache.Items) do
  begin
    Point := Cache.Items[I];
    if Point.Name <> 'c:pt' then Continue;
    At := StrToIntDef(Point.Attribute('idx'), -1);
    if (At < 0) or (At >= MaxPoints) then Continue;
    while Result.Count <= At do
      Result.Add('');
    if Point.Child('c:v') <> nil then
      Result[At] := LettersOf(Point.Child('c:v'));
  end;
end;

function ReadNumbers(Node: TXmlNode; out Format: string): TDoubles;
var
  List: TStringList;
  I: Integer;
begin
  Result := nil;
  List := ReadPoints(Node, Format);
  try
    SetLength(Result, List.Count);
    for I := 0 to List.Count - 1 do
      Result[I] := NumberOf(List[I], Unset);
  finally
    List.Free;
  end;
end;

{ All letters of the a:t below a node, a line for each paragraph }
function RichText(Node: TXmlNode): string;
var
  I: Integer;
begin
  Result := '';
  if Node = nil then Exit;
  if Node.Name = 'a:t' then
    Exit(LettersOf(Node));
  for I := 0 to High(Node.Items) do
  begin
    if (Node.Items[I].Name = 'a:p') and (Result <> '') then
      Result := Result + ' ';
    Result := Result + RichText(Node.Items[I]);
  end;
end;

{ The first a:defRPr or a:rPr below a node }
function LookIn(Node: TXmlNode): TXmlNode;
var
  I: Integer;
begin
  Result := nil;
  if Node = nil then Exit;
  if (Node.Name = 'a:defRPr') or (Node.Name = 'a:rPr') then
    if (Node.Attributes <> nil) or (Node.Items <> nil) then
      Exit(Node);
  for I := 0 to High(Node.Items) do
  begin
    Result := LookIn(Node.Items[I]);
    if Result <> nil then Exit;
  end;
end;

function SizeIn(Look: TXmlNode; Default: Double): Double;
begin
  Result := Default;
  if Look <> nil then
    Result := EnsureRange(EmuOf(Look, 'sz', Default * 100) / 100, 1, 400);
end;

constructor TSlideChart.Create(Root: TXmlNode; ATheme: TSlideTheme; const APart: string);
var
  Chart, Plot, Node, Look: TXmlNode;
  I, K, Known: Integer;
  Kind: TChartKind;
  Grouping: string;
begin
  inherited Create;
  Categories := TStringList.Create;
  FTheme := TSlideTheme.Create(nil);
  FTheme.Assign(ATheme);
  FPart := APart;
  Chart := NodeAt(Root, 'c:chart');
  Plot := NodeAt(Chart, 'c:plotArea');
  if Plot = nil then
    raise ESlideFile.Create('no chart');
  TextSize := 10;
  TextColor := FTheme.Scheme('tx1');
  if TextColor = NoColor then
    TextColor := $FF000000;
  Look := LookIn(NodeAt(Root, 'c:txPr'));
  TextSize := SizeIn(Look, 10);
  if FTheme.ColorIn(NodeAt(Look, 'a:solidFill')) <> NoColor then
    TextColor := FTheme.ColorIn(NodeAt(Look, 'a:solidFill'));
  Font := AttributeAt(Look, 'a:latin', 'typeface');
  if Font = '' then
    Font := '+mn-lt';
  Font := FTheme.Font(Font);
  if Font = '' then
    Font := 'Calibri';
  Gap := 150;
  Hole := 0;
  VaryColors := True;
  Back := FTheme.FillIn(NodeAt(Root, 'c:spPr'), FPart);
  Border := FTheme.StrokeIn(NodeAt(Root, 'c:spPr'), FPart);
  PlotBack := FTheme.FillIn(NodeAt(Plot, 'c:spPr'), FPart);
  Known := 0;
  for I := 0 to High(Plot.Items) do
    if (Copy(Plot.Items[I].Name, Length(Plot.Items[I].Name) - 1, 2) = 'Ax') then
      ReadAxis(Plot.Items[I]);
  for I := 0 to High(Plot.Items) do
  begin
    Node := Plot.Items[I];
    case Node.Name of
      'c:barChart', 'c:bar3DChart': Kind := ckBar;
      'c:lineChart', 'c:line3DChart': Kind := ckLine;
      'c:areaChart', 'c:area3DChart': Kind := ckArea;
      'c:pieChart', 'c:pie3DChart', 'c:doughnutChart', 'c:ofPieChart': Kind := ckPie;
      'c:scatterChart': Kind := ckScatter;
      'c:bubbleChart': Kind := ckBubble;
      'c:radarChart': Kind := ckRadar;
    else
      Continue;
    end;
    Inc(Known);
    Grouping := ValOf(Node, 'c:grouping');
    if (Kind = ckBar) or (Known = 1) then
    begin
      IsStacked := (Grouping = 'stacked') or (Grouping = 'percentStacked');
      IsPercent := Grouping = 'percentStacked';
    end;
    case Kind of
      ckBar:
        begin
          IsHorizontal := ValOf(Node, 'c:barDir') = 'bar';
          Gap := EnsureRange(NumberOf(ValOf(Node, 'c:gapWidth'), 150), 0, 500);
          Overlap := EnsureRange(NumberOf(ValOf(Node, 'c:overlap'), 0), -100, 100);
        end;
      ckPie:
        begin
          VaryColors := IsOn(Node, 'c:varyColors', True);
          StartAngle := NumberOf(ValOf(Node, 'c:firstSliceAng'), 0);
          if Node.Name = 'c:doughnutChart' then
            Hole := EnsureRange(NumberOf(ValOf(Node, 'c:holeSize'), 50), 10, 90);
        end;
      ckRadar: IsFilledNet := ValOf(Node, 'c:radarStyle') = 'filled';
    end;
    for K := 0 to High(Node.Items) do
      if Node.Items[K].Name = 'c:ser' then
        ReadSeries(Node.Items[K], Kind, Node);
  end;
  if Known = 0 then
    raise ESlideFile.Create('a kind of chart that is not known');
  { The title }
  Node := NodeAt(Chart, 'c:title');
  if Node <> nil then
  begin
    Title := RichText(NodeAt(Node, 'c:tx'));
    if (Title = '') and (Length(Series) = 1) then
      Title := Series[0].Name;
    Look := LookIn(NodeAt(Node, 'c:tx'));
    if Look = nil then
      Look := LookIn(NodeAt(Node, 'c:txPr'));
    TitleSize := SizeIn(Look, 18);
    TitleBold := (Look = nil) or (Look.Attribute('b', '1') <> '0');
    TitleColor := FTheme.ColorIn(NodeAt(Look, 'a:solidFill'));
    if TitleColor = NoColor then
      TitleColor := TextColor;
  end;
  Node := NodeAt(Chart, 'c:legend');
  if Node <> nil then
  begin
    Legend := ValOf(Node, 'c:legendPos', 'r');
    LegendTextSize := SizeIn(LookIn(NodeAt(Node, 'c:txPr')), TextSize);
  end;
end;

destructor TSlideChart.Destroy;
begin
  Categories.Free;
  FTheme.Free;
  inherited;
end;

function TSlideChart.ReadLabels(Node: TXmlNode; const Base: TChartLabels): TChartLabels;
var
  Look: TXmlNode;
begin
  Result := Base;
  Node := NodeAt(Node, 'c:dLbls');
  if Node = nil then Exit;
  Result.Value := IsOn(Node, 'c:showVal');
  Result.Percent := IsOn(Node, 'c:showPercent');
  Result.Category := IsOn(Node, 'c:showCatName');
  Result.Series := IsOn(Node, 'c:showSerName');
  if NodeAt(Node, 'c:numFmt') <> nil then
    Result.Format := AttributeAt(Node, 'c:numFmt', 'formatCode');
  Look := LookIn(NodeAt(Node, 'c:txPr'));
  if Look <> nil then
  begin
    Result.Size := SizeIn(Look, TextSize);
    Result.Color := FTheme.ColorIn(NodeAt(Look, 'a:solidFill'));
  end;
end;

procedure TSlideChart.ReadSeries(Node: TXmlNode; Kind: TChartKind; Plot: TXmlNode);
var
  New: TChartSeries;
  Names, Axes: TStringList;
  Format, Symbol: string;
  I, At: Integer;
begin
  New := Default(TChartSeries);
  New.Kind := Kind;
  New.Number := StrToIntDef(ValOf(Node, 'c:idx'), Length(Series));
  Names := ReadPoints(NodeAt(Node, 'c:tx'), Format);
  try
    if Names.Count > 0 then
      New.Name := Names[0]
    else if NodeAt(Node, 'c:tx/c:v') <> nil then
      New.Name := LettersOf(NodeAt(Node, 'c:tx/c:v'));
  finally
    Names.Free;
  end;
  if Kind in [ckScatter, ckBubble] then
  begin
    New.Values := ReadNumbers(NodeAt(Node, 'c:yVal'), New.Format);
    New.Across := ReadNumbers(NodeAt(Node, 'c:xVal'), Format);
    New.Sizes := ReadNumbers(NodeAt(Node, 'c:bubbleSize'), Format);
  end
  else
  begin
    New.Values := ReadNumbers(NodeAt(Node, 'c:val'), New.Format);
    Names := ReadPoints(NodeAt(Node, 'c:cat'), Format);
    try
      { Numbers such as dates are shown with their format. }
      if (Format <> '') then
        for I := 0 to Names.Count - 1 do
          if NumberOf(Names[I], Unset) <> Unset then
            Names[I] := ChartNumber(NumberOf(Names[I], 0), Format);
      if Names.Count > Categories.Count then
        Categories.Assign(Names);
    finally
      Names.Free;
    end;
  end;
  New.Fill := FTheme.FillIn(NodeAt(Node, 'c:spPr'), FPart);
  New.Stroke := FTheme.StrokeIn(NodeAt(Node, 'c:spPr'), FPart);
  New.Smooth := IsOn(Node, 'c:smooth');
  Symbol := ValOf(Node, 'c:marker/c:symbol');
  case Kind of
    ckLine: New.HasMarks := (Symbol <> 'none') and ((Symbol <> '') or IsOn(Plot, 'c:marker'));
    ckRadar: New.HasMarks := (Symbol <> 'none') and (ValOf(Plot, 'c:radarStyle') = 'marker');
    ckScatter: New.HasMarks := Symbol <> 'none';
  end;
  New.Labels := ReadLabels(Node, ReadLabels(Plot, Default(TChartLabels)));
  for I := 0 to High(Node.Items) do
    if Node.Items[I].Name = 'c:dPt' then
    begin
      At := StrToIntDef(ValOf(Node.Items[I], 'c:idx'), -1);
      if (At < 0) or (At > 20000) then Continue;
      if At > High(New.PointFills) then
        SetLength(New.PointFills, At + 1);
      New.PointFills[At] := FTheme.FillIn(NodeAt(Node.Items[I], 'c:spPr'), FPart);
    end;
  { The axes that the plot says are its own }
  if SecondValue.Given then
  begin
    Axes := TStringList.Create;
    try
      for I := 0 to High(Plot.Items) do
        if Plot.Items[I].Name = 'c:axId' then
          Axes.Add(Plot.Items[I].Attribute('val'));
      New.IsSecond := (Axes.IndexOf(SecondValue.Id) >= 0) and not (Kind in [ckPie, ckRadar]);
    finally
      Axes.Free;
    end;
  end;
  SetLength(Series, Length(Series) + 1);
  Series[High(Series)] := New;
end;

procedure TSlideChart.ReadAxis(Node: TXmlNode);
var
  Axis: TChartAxis;
  Look: TXmlNode;
  Stroke: TSlideStroke;
  Place: string;
begin
  Axis := Default(TChartAxis);
  Axis.Given := True;
  Axis.Id := ValOf(Node, 'c:axId');
  Axis.Hidden := IsOn(Node, 'c:delete');
  Axis.HasNoLabels := ValOf(Node, 'c:tickLblPos') = 'none';
  Axis.HasGrid := NodeAt(Node, 'c:majorGridlines') <> nil;
  Axis.Reversed := ValOf(Node, 'c:scaling/c:orientation') = 'maxMin';
  Axis.Low := NumberOf(ValOf(Node, 'c:scaling/c:min'), Unset);
  Axis.High := NumberOf(ValOf(Node, 'c:scaling/c:max'), Unset);
  Axis.Step := NumberOf(ValOf(Node, 'c:majorUnit'), 0);
  Axis.GridColor := $FFD9D9D9;
  Stroke := FTheme.StrokeIn(NodeAt(Node, 'c:majorGridlines/c:spPr'), FPart);
  if Stroke.IsDrawn then
    Axis.GridColor := Stroke.Color
  else if Stroke.Given and (Stroke.Fill.Kind = fkNone) then
    Axis.HasGrid := False;
  Axis.LineColor := $FF868686;
  Stroke := FTheme.StrokeIn(NodeAt(Node, 'c:spPr'), FPart);
  if Stroke.IsDrawn then
    Axis.LineColor := Stroke.Color
  else
    Axis.HasNoLine := Stroke.Given and (Stroke.Fill.Kind = fkNone);
  Look := LookIn(NodeAt(Node, 'c:txPr'));
  Axis.Size := SizeIn(Look, TextSize);
  Axis.Bold := (Look <> nil) and IsTrue(Look.Attribute('b', '0'));
  Axis.Color := FTheme.ColorIn(NodeAt(Look, 'a:solidFill'));
  if Axis.Color = NoColor then
    Axis.Color := TextColor;
  Axis.Title := RichText(NodeAt(Node, 'c:title/c:tx'));
  Axis.Format := AttributeAt(Node, 'c:numFmt', 'formatCode');
  if Axis.Format = 'General' then
    Axis.Format := '';
  Place := ValOf(Node, 'c:axPos');
  Axis.IsFar := (Place = 'r') or (Place = 't');
  if Node.Name <> 'c:valAx' then
  begin
    { The second one only serves the second axis for numbers. }
    if not Category.Given then
      Category := Axis;
  end
  else if not Value.Given then
    Value := Axis
  else if not Category.Given and ((Place = 'b') or (Place = 't')) then
    { Points have two axes with numbers. }
    Category := Axis
  else if not Category.Given then
  begin
    Category := Value;
    Value := Axis;
  end
  else if not SecondValue.Given then
    SecondValue := Axis;
end;

{ Drawing }

function TSlideChart.ColorOf(Series, Point: Integer): TSlideColor;
var
  Number: Integer;
begin
  Number := Self.Series[Series].Number;
  if (Self.Series[Series].Kind = ckPie) and VaryColors then
    Number := Point;
  Result := FTheme.Scheme('accent' + IntToStr(Number mod 6 + 1));
  if Result = NoColor then
    Result := $FF4472C4;
end;

function TSlideChart.FillOf(Series, Point: Integer): TSlideFill;
begin
  if (Point >= 0) and (Point <= High(Self.Series[Series].PointFills)) and
    Self.Series[Series].PointFills[Point].IsGiven then
    Exit(Self.Series[Series].PointFills[Point]);
  if Self.Series[Series].Fill.IsGiven then
    Exit(Self.Series[Series].Fill);
  Result := Default(TSlideFill);
  Result.Kind := fkSolid;
  Result.Color := ColorOf(Series, Point);
end;

function TSlideChart.LineOf(Series: Integer): TSlidePen;
begin
  Result := Default(TSlidePen);
  Result.Color := ColorOf(Series, 0);
  Result.Width := PointsToPixels(2.25);
  Result.Cap := 'round';
  Result.Join := 'round';
  with Self.Series[Series].Stroke do
    if Given then
    begin
      if Fill.Kind = fkNone then
        Result.Color := NoColor
      else if IsDrawn then
        Result.Color := Color;
      if Width > 0 then
        Result.Width := Max(EmuToPixels(Width), 0.75);
      Result.Dash := DashesOf(Dash, Result.Width);
    end;
end;

function TSlideChart.MarkColor(Series: Integer): TSlideColor;
begin
  Result := LineOf(Series).Color;
  if Result = NoColor then
    Result := ColorOf(Series, 0);
end;

function TSlideChart.LabelColor(Series: Integer): TSlideColor;
begin
  Result := Self.Series[Series].Labels.Color;
  if Result = NoColor then
    Result := TextColor;
end;

function TSlideChart.Stacks(Series: Integer): Boolean;
begin
  Result := IsStacked and ((Self.Series[Series].Kind <> ckLine) or
    (Self.Series[0].Kind = ckLine));
end;

procedure TSlideChart.Rule(X1, Y1, X2, Y2: Double; Color: TSlideColor; Width: Double);
var
  Path: TSlidePath;
  Pen: TSlidePen;
begin
  Path.Clear;
  Path.M(X1, Y1);
  Path.L(X2, Y2);
  Pen := Default(TSlidePen);
  Pen.Color := Color;
  Pen.Width := Width;
  FCanvas.StrokePath(Path, Pen);
end;

procedure TSlideChart.Mark(X, Y, Radius: Double; Color: TSlideColor);
var
  Path: TSlidePath;
begin
  Path.Clear;
  Path.Ellipse(X, Y, Radius, Radius);
  FCanvas.FillPath(Path, SolidInk(Color));
end;

function TSlideChart.WidthOf(const Text: string; Size: Double; Bold: Boolean): Double;
var
  Style: TLetterStyle;
begin
  if Text = '' then Exit(0);
  Style := Default(TLetterStyle);
  Style.Font := Font;
  Style.Size := Size;
  Style.Bold := Bold;
  Result := FPainter.Metrics.Measure(Text, Style);
end;

{ The bytes of the last letter }
function ClusterBefore(const Text: string): Integer;
begin
  Result := 1;
  while (Result < Length(Text)) and (Ord(Text[Length(Text) - Result + 1]) and $C0 = $80) do
    Inc(Result);
end;

function TSlideChart.Shortened(const Text: string; Room, Size: Double; Bold: Boolean): string;
begin
  Result := Text;
  if WidthOf(Text, Size, Bold) <= Room then Exit;
  while (Result <> '') and (WidthOf(Result + '…', Size, Bold) > Room) do
    SetLength(Result, Length(Result) - ClusterBefore(Result));
  Result := TrimRight(Result) + '…';
end;

{ Lines of the text that fit the room; nothing when a word is too long, or when more than
  three lines are needed. Text of Chinese, Japanese or Korean letters breaks anywhere. }
function TSlideChart.Wrapped(const Text: string; Room, Size: Double; Bold: Boolean): TStringArray;
var
  Line, Next, Step: string;
  At, Stop: Integer;
  HasWide: Boolean;

  procedure Keep(const S: string);
  begin
    if Trim(S) <> '' then
      Insert(Trim(S), Result, Length(Result));
  end;

begin
  Result := nil;
  HasWide := False;
  Line := '';
  At := 1;
  while At <= Length(Text) do
  begin
    Stop := At + 1;
    if Text[At] >= #$E3 then
    begin
      HasWide := True;
      while (Stop <= Length(Text)) and (Ord(Text[Stop]) and $C0 = $80) do
        Inc(Stop);
    end
    else
      while (Stop <= Length(Text)) and (Text[Stop - 1] <> ' ') and (Text[Stop] < #$E3) do
        Inc(Stop);
    Step := Copy(Text, At, Stop - At);
    Next := Line + Step;
    if (Line <> '') and (WidthOf(TrimRight(Next), Size, Bold) > Room) then
    begin
      Keep(Line);
      Next := Step;
    end;
    if WidthOf(TrimRight(Next), Size, Bold) > Room then
      Exit(nil);
    Line := Next;
    At := Stop;
  end;
  Keep(Line);
  if (Length(Result) > 3) and not (HasWide and (Length(Result) <= 7)) then
    Result := nil;
end;

procedure TSlideChart.Letters(const Text: string; X, Middle, Size: Double; Color: TSlideColor;
  Align: Integer; Bold: Boolean);
begin
  FPainter.DrawLabel(FCanvas, Text, Font, X, Middle, Size, Color, Align, Bold);
end;

{ Text that goes up, with its middle at a height }
procedure TSlideChart.UpLetters(const Text: string; Middle, Y, Size: Double; Color: TSlideColor;
  Bold: Boolean);
begin
  FCanvas.Save;
  FCanvas.Move(Middle, Y);
  FCanvas.Turn(-90);
  Letters(Text, 0, 0, Size, Color, 0, Bold);
  FCanvas.Restore;
end;

function TSlideChart.LabelOf(Series, Point: Integer; Total: Double): string;
var
  Amount: Double;
  Pattern: string;

  procedure Add(const Text: string);
  begin
    if Text = '' then Exit;
    if Result <> '' then
      Result := Result + ', ';
    Result := Result + Text;
  end;

begin
  Result := '';
  with Self.Series[Series] do
  begin
    Amount := Values[Point];
    if Amount = Unset then Exit;
    if Labels.Series then
      Add(Name);
    if Labels.Category and (Point < Categories.Count) then
      Add(Categories[Point]);
    Pattern := Labels.Format;
    if Labels.Value then
    begin
      if (Pattern = '') or (Pattern = 'General') then
        Pattern := Format;
      Add(ChartNumber(Amount, Pattern));
    end;
    if Labels.Percent and (Total > 0) then
    begin
      if Labels.Value or (Pos('%', Pattern) = 0) then
        Pattern := '0%';
      Add(ChartNumber(Amount / Total, Pattern));
    end;
  end;
end;

procedure TSlideChart.Draw(Painter: TSlidePainter; Canvas: TSlideCanvas; W, H: Double);
var
  Room: TChartArea;
  Path: TSlidePath;
  Size, Taken, Edge: Double;
  Names: TStringList;
begin
  FPainter := Painter;
  FCanvas := Canvas;
  Path.Clear;
  Path.Rect(0, 0, W, H);
  Painter.Fill(Canvas, Path, Back, 0, 0, W, H);
  if Series <> nil then
  begin
    Edge := Max(4, Min(W, H) * 0.02);
    Room.X := Edge;
    Room.Y := Edge;
    Room.W := W - 2 * Edge;
    Room.H := H - 2 * Edge;
    if Title <> '' then
    begin
      Size := PointsToPixels(TitleSize);
      while (Size > 6) and (WidthOf(Title, Size, TitleBold) > Room.W) do
        Size := Size * 0.9;
      Letters(Title, W / 2, Edge + Size * 0.6, Size, TitleColor, 0, TitleBold);
      Room.Y := Room.Y + Size * 1.5;
      Room.H := Room.H - Size * 1.5;
    end;
    Size := PointsToPixels(LegendTextSize);
    Names := nil;
    try
      if Legend <> '' then
      begin
        Taken := LegendSize(Size, Names);
        if Names.Count > 0 then
          case Legend of
            't':
              begin
                DrawLegend(Room, Names, Size);
                Room.Y := Room.Y + Size * 1.8;
                Room.H := Room.H - Size * 1.8;
              end;
            'b':
              begin
                DrawLegend(Room, Names, Size);
                Room.H := Room.H - Size * 1.8;
              end;
            'l':
              begin
                Taken := Min(Taken, Room.W * 0.4);
                DrawLegend(Room, Names, Size);
                Room.X := Room.X + Taken;
                Room.W := Room.W - Taken;
              end;
          else
            Taken := Min(Taken, Room.W * 0.4);
            DrawLegend(Room, Names, Size);
            Room.W := Room.W - Taken;
          end;
      end;
    finally
      Names.Free;
    end;
    if (Room.W > 20) and (Room.H > 20) then
      case Series[0].Kind of
        ckPie: DrawPies(Room);
        ckScatter, ckBubble: DrawPoints(Room);
        ckRadar: DrawNet(Room);
      else
        DrawPlot(Room);
      end;
  end;
  Path.Clear;
  Path.Rect(0, 0, W, H);
  Painter.Stroke(Canvas, Path, Border);
end;

{ The width of a legend at a side. The objects of Names are the numbers of what they stand for. }
function TSlideChart.LegendSize(Size: Double; out Names: TStringList): Double;
var
  I: Integer;
begin
  Names := TStringList.Create;
  if (Series[0].Kind = ckPie) and VaryColors then
    for I := 0 to Min(Categories.Count, Length(Series[0].Values)) - 1 do
      Names.AddObject(Categories[I], TObject(PtrInt(I)))
  else
    for I := 0 to High(Series) do
      if Series[I].Name <> '' then
        Names.AddObject(Series[I].Name, TObject(PtrInt(I)));
  Result := 0;
  for I := 0 to Names.Count - 1 do
    Result := Max(Result, WidthOf(Names[I], Size));
  Result := Result + Size * 1.6;
end;

procedure TSlideChart.DrawLegend(const Room: TChartArea; Names: TStringList; Size: Double);
var
  I, Number: Integer;
  X, Y, Total, Wide: Double;
  Path: TSlidePath;
  Swatch: TSlideFill;
  Pen: TSlidePen;

  procedure Entry(Index: Integer);
  begin
    Number := PtrInt(Names.Objects[Index]);
    if (Series[0].Kind = ckPie) and VaryColors then
      Swatch := FillOf(0, Number)
    else
      Swatch := FillOf(Number, -1);
    if (Series[0].Kind <> ckPie) and (Series[Number].Kind in [ckLine, ckScatter, ckRadar]) then
    begin
      Pen := LineOf(Number);
      if Pen.Color = NoColor then
        Mark(X + Size * 0.4, Y, Size * 0.22, FillOf(Number, -1).Color)
      else
        Rule(X, Y, X + Size * 0.8, Y, Pen.Color, Pen.Width);
    end
    else
    begin
      Path.Clear;
      Path.Rect(X + Size * 0.15, Y - Size * 0.25, Size * 0.5, Size * 0.5);
      FPainter.Fill(FCanvas, Path, Swatch, X, Y - Size * 0.25, Size * 0.5, Size * 0.5);
    end;
    Letters(Names[Index], X + Size, Y, Size, TextColor);
  end;

begin
  if (Legend = 't') or (Legend = 'b') then
  begin
    Total := 0;
    for I := 0 to Names.Count - 1 do
      Total := Total + WidthOf(Names[I], Size) + Size * 1.8;
    X := Max(Room.X, Room.X + (Room.W - Total) / 2);
    Y := Room.Y + Size * 0.8;
    if Legend = 'b' then
      Y := Room.Y + Room.H - Size * 0.7;
    for I := 0 to Names.Count - 1 do
    begin
      { What does not fit any more is left out. }
      if X + WidthOf(Names[I], Size) + Size > Room.X + Room.W + Size then Break;
      Entry(I);
      X := X + WidthOf(Names[I], Size) + Size * 1.8;
    end;
    Exit;
  end;
  Wide := Size * 1.6;
  for I := 0 to Names.Count - 1 do
    Wide := Max(Wide, WidthOf(Names[I], Size) + Size * 1.6);
  X := Room.X;
  if Legend <> 'l' then
    X := Room.X + Room.W - Min(Wide, Room.W * 0.4) + Size * 0.4;
  Total := Names.Count * Size * 1.5;
  Y := Room.Y + Size * 0.8;
  if (Legend <> 'tr') and (Total < Room.H) then
    Y := Room.Y + (Room.H - Total) / 2 + Size * 0.75;
  for I := 0 to Names.Count - 1 do
  begin
    if Y > Room.Y + Room.H then Break;
    Entry(I);
    Y := Y + Size * 1.5;
  end;
end;

{ Pies and rings }

procedure TSlideChart.DrawPies(const Room: TChartArea);
var
  S, P: Integer;
  X, Y, Radius, Inner, Ring, Total, Start, Sweep, Middle, Size, Far: Double;
  Path: TSlidePath;
  Pen: TSlidePen;
  Text: string;
  Color: TSlideColor;
  HasLabels: Boolean;

  function IsShown(Series, Point: Integer): Boolean;
  begin
    Result := (Self.Series[Series].Values[Point] <> Unset) and
      (Self.Series[Series].Values[Point] > 0);
  end;

begin
  X := Room.X + Room.W / 2;
  Y := Room.Y + Room.H / 2;
  Radius := Min(Room.W, Room.H) / 2 * 0.94;
  Inner := Radius * Hole / 100;
  { A pie shows the first series only. A ring has one for each. }
  Ring := Radius - Inner;
  if Hole > 0 then
    Ring := Ring / Length(Series);
  Pen := Default(TSlidePen);
  Pen.Color := $FFFFFFFF;
  Pen.Width := 1;
  Pen.Join := 'round';
  for S := 0 to High(Series) do
  begin
    if (S > 0) and (Hole = 0) then Break;
    Total := 0;
    for P := 0 to High(Series[S].Values) do
      if IsShown(S, P) then
        Total := Total + Series[S].Values[P];
    if Total <= 0 then Continue;
    Start := StartAngle - 90;
    for P := 0 to High(Series[S].Values) do
    begin
      if not IsShown(S, P) then Continue;
      Sweep := Series[S].Values[P] / Total * 360;
      Path.Clear;
      if Hole > 0 then
      begin
        Path.MoveArc(X, Y, Inner + Ring * (S + 1), Inner + Ring * (S + 1), Start, Sweep);
        Path.LineArc(X, Y, Inner + Ring * S, Inner + Ring * S, Start + Sweep, -Sweep);
      end
      else
      begin
        if Sweep < 359.99 then
        begin
          Path.M(X, Y);
          Path.LineArc(X, Y, Radius, Radius, Start, Sweep);
        end
        else
          Path.MoveArc(X, Y, Radius, Radius, Start, Sweep);
      end;
      Path.Z;
      FPainter.Fill(FCanvas, Path, FillOf(S, P), X - Radius, Y - Radius, 2 * Radius, 2 * Radius);
      if Series[S].Stroke.Given then
        FPainter.Stroke(FCanvas, Path, Series[S].Stroke, True)
      else
        FCanvas.StrokePath(Path, Pen);
      Start := Start + Sweep;
    end;
    with Series[S].Labels do
      HasLabels := Value or Percent or Category or Series;
    if not HasLabels then Continue;
    Size := PointsToPixels(TextSize);
    if Series[S].Labels.Size > 0 then
      Size := PointsToPixels(Series[S].Labels.Size);
    Start := StartAngle - 90;
    for P := 0 to High(Series[S].Values) do
    begin
      if not IsShown(S, P) then Continue;
      Sweep := Series[S].Values[P] / Total * 360;
      Middle := (Start + Sweep / 2) * Pi / 180;
      Far := Radius * 0.68;
      if Hole > 0 then
        Far := Inner + Ring * (S + 0.5);
      Text := LabelOf(S, P, Total);
      Color := Series[S].Labels.Color;
      if Color = NoColor then
        Color := TextColor;
      Letters(Text, X + Far * Cos(Middle), Y + Far * Sin(Middle), Size, Color, 0);
      Start := Start + Sweep;
    end;
  end;
end;

{ Curves through points }

procedure AddCurve(var Path: TSlidePath; const Points: TDoubles; Smooth: Boolean);
var
  I, Last: Integer;

  function At(Index, Axis: Integer): Double;
  begin
    Result := Points[EnsureRange(Index, 0, Last) * 2 + Axis];
  end;

begin
  Last := Length(Points) div 2 - 1;
  if Last < 0 then Exit;
  Path.M(Points[0], Points[1]);
  for I := 1 to Last do
    if Smooth then
      Path.C(At(I - 1, 0) + (At(I, 0) - At(I - 2, 0)) / 6, At(I - 1, 1) + (At(I, 1) -
        At(I - 2, 1)) / 6, At(I, 0) - (At(I + 1, 0) - At(I - 1, 0)) / 6, At(I, 1) -
        (At(I + 1, 1) - At(I - 1, 1)) / 6, At(I, 0), At(I, 1))
    else
      Path.L(At(I, 0), At(I, 1));
end;

procedure AddPoint(var Points: TDoubles; X, Y: Double);
begin
  SetLength(Points, Length(Points) + 2);
  Points[High(Points) - 1] := X;
  Points[High(Points)] := Y;
end;

{ Columns, bars, lines and areas }

procedure TSlideChart.DrawPlot(Room: TChartArea);
var
  Count, S, P, Bars, Bar, I, Skip, LineCount: Integer;
  Size, CategorySize, LabelRoom, CategoryRoom, Slot, Thick, First, Longest, X, Y, Zero, Top,
    Bottom, Amount, Next: Double;
  Lowest, Highest: array[Boolean] of Double;
  Scales: array[Boolean] of TChartScale;
  Above, Below, Sums: TDoubles;
  HasSecond, Turned, Drawn: Boolean;
  Lines: TStringArray;
  Path: TSlidePath;
  Points, Base: TDoubles;
  Text: string;
  Line: TSlideStroke;

  function NumberAt(Series, Point: Integer): Double;
  begin
    Result := Unset;
    if Point <= High(Self.Series[Series].Values) then
      Result := Self.Series[Series].Values[Point];
    if (Result <> Unset) and IsPercent and Stacks(Series) then
      if Sums[Point] > 0 then
        Result := Result / Sums[Point] * 100
      else
        Result := 0;
  end;

  { The place of a number along the axis }
  function PlaceOf(Number: Double; Second: Boolean): Double;
  var
    Part: Double;
  begin
    with Scales[Second] do
      Part := EnsureRange((Number - Low) / (High - Low), 0, 1);
    if Value.Reversed and not Second then
      Part := 1 - Part;
    if IsHorizontal then
      Result := Room.X + Part * Room.W
    else
      Result := Room.Y + (1 - Part) * Room.H;
  end;

  function SlotOf(Point: Integer): Double;
  begin
    if Category.Reversed <> IsHorizontal then
      Point := Count - 1 - Point;
    Result := First + Point * Slot;
  end;

  procedure Stretch(Second: Boolean; Number: Double);
  begin
    Lowest[Second] := Min(Lowest[Second], Number);
    Highest[Second] := Max(Highest[Second], Number);
  end;

  function TickText(Number: Double; Second: Boolean): string;
  begin
    if IsPercent and not Second then
      Exit(ChartNumber(Number, '0') + '%');
    if Second then
      Result := ChartNumber(Number, SecondValue.Format)
    else
      Result := ChartNumber(Number, Value.Format);
  end;

  function TickRoom(Second: Boolean; const Axis: TChartAxis): Double;
  var
    N: Integer;
  begin
    Result := 0;
    if Axis.Hidden or Axis.HasNoLabels then Exit;
    for N := 0 to High(Scales[Second].Ticks) do
      Result := Max(Result, WidthOf(TickText(Scales[Second].Ticks[N], Second),
        PointsToPixels(Axis.Size), Axis.Bold));
    Result := Result + PointsToPixels(Axis.Size) * 0.6;
  end;

begin
  Count := Max(Categories.Count, 1);
  HasSecond := False;
  Bars := 0;
  for S := 0 to High(Series) do
  begin
    Count := Max(Count, Length(Series[S].Values));
    if Series[S].IsSecond then
      HasSecond := True;
    if Series[S].Kind = ckBar then
      Inc(Bars);
  end;
  Sums := nil;
  SetLength(Sums, Count);
  for S := 0 to High(Series) do
    if Stacks(S) then
      for P := 0 to High(Series[S].Values) do
        if Series[S].Values[P] <> Unset then
          Sums[P] := Sums[P] + Abs(Series[S].Values[P]);
  Lowest[False] := 0;
  Lowest[True] := 0;
  Highest[False] := 0;
  Highest[True] := 0;
  Above := nil;
  Below := nil;
  SetLength(Above, Count);
  SetLength(Below, Count);
  for S := 0 to High(Series) do
    for P := 0 to Count - 1 do
    begin
      Amount := NumberAt(S, P);
      if Amount = Unset then Continue;
      if Stacks(S) then
      begin
        if Amount >= 0 then
          Above[P] := Above[P] + Amount
        else
          Below[P] := Below[P] + Amount;
        Stretch(Series[S].IsSecond, Above[P]);
        Stretch(Series[S].IsSecond, Below[P]);
      end
      else
        Stretch(Series[S].IsSecond, Amount);
    end;
  Size := PointsToPixels(Value.Size);
  if Size = 0 then
    Size := PointsToPixels(TextSize);
  CategorySize := PointsToPixels(Category.Size);
  if CategorySize = 0 then
    CategorySize := Size;
  if IsHorizontal then
    Skip := EnsureRange(Floor(Room.W / (Size * 5)), 3, 10)
  else
    Skip := EnsureRange(Floor(Room.H / (Size * 1.75)), 3, 10);
  if IsPercent then
  begin
    if Lowest[False] < 0 then
      Lowest[False] := -100;
    Scales[False] := ChartScale(Lowest[False], 100, Lowest[False], 100, Value.Step, Skip);
  end
  else
    Scales[False] := ChartScale(Lowest[False], Highest[False], Value.Low, Value.High, Value.Step,
      Skip);
  Scales[True] := ChartScale(Lowest[True], Highest[True], SecondValue.Low, SecondValue.High,
    SecondValue.Step, Skip);
  { The titles of the axes, and the numbers beside them }
  if (Value.Title <> '') and not Value.Hidden then
    if IsHorizontal then
    begin
      Letters(Value.Title, Room.X + Room.W / 2, Room.Y + Room.H - Size * 0.6, Size, Value.Color,
        0, True);
      Room.H := Room.H - Size * 1.6;
    end
    else
    begin
      UpLetters(Value.Title, Room.X + Size * 0.6, Room.Y + Room.H / 2, Size, Value.Color, True);
      Room.X := Room.X + Size * 1.6;
      Room.W := Room.W - Size * 1.6;
    end;
  if (Category.Title <> '') and not Category.Hidden then
    if IsHorizontal then
    begin
      UpLetters(Category.Title, Room.X + CategorySize * 0.6, Room.Y + Room.H / 2, CategorySize,
        Category.Color, True);
      Room.X := Room.X + CategorySize * 1.6;
      Room.W := Room.W - CategorySize * 1.6;
    end
    else
    begin
      Letters(Category.Title, Room.X + Room.W / 2, Room.Y + Room.H - CategorySize * 0.6,
        CategorySize, Category.Color, 0, True);
      Room.H := Room.H - CategorySize * 1.6;
    end;
  Longest := 0;
  for P := 0 to Categories.Count - 1 do
    Longest := Max(Longest, WidthOf(Categories[P], CategorySize, Category.Bold));
  Turned := False;
  LineCount := 1;
  LabelRoom := TickRoom(False, Value);
  CategoryRoom := 0;
  Drawn := not Category.Hidden and not Category.HasNoLabels and (Categories.Count > 0);
  if IsHorizontal then
  begin
    if Drawn then
      CategoryRoom := Min(Longest, Room.W * 0.4) + CategorySize * 0.6;
    Room.X := Room.X + CategoryRoom;
    Room.W := Room.W - CategoryRoom - Size;
    if LabelRoom > 0 then
      Room.H := Room.H - Size * 1.6;
  end
  else
  begin
    Room.Y := Room.Y + Size * 0.6;
    Room.H := Room.H - Size * 0.6;
    if Value.IsFar and not HasSecond then
      Room.W := Room.W - LabelRoom
    else
    begin
      Room.X := Room.X + LabelRoom;
      Room.W := Room.W - LabelRoom;
    end;
    if HasSecond then
      Room.W := Room.W - TickRoom(True, SecondValue);
    if Drawn then
    begin
      Turned := (Longest > Room.W / Count * 1.05) and (Count > 1);
      LineCount := 1;
      if Turned then
      begin
        { Lines below each other come before letters on a slope. }
        for P := 0 to Categories.Count - 1 do
        begin
          if Trim(Categories[P]) = '' then Continue;
          Lines := Wrapped(Categories[P], Room.W / Count * 0.95, CategorySize, Category.Bold);
          if Lines = nil then
          begin
            LineCount := 0;
            Break;
          end;
          LineCount := Max(LineCount, Length(Lines));
        end;
        if LineCount * CategorySize * 1.2 > Room.H * 0.4 then
          LineCount := 0;
        Turned := LineCount = 0;
      end;
      CategoryRoom := CategorySize * (0.4 + 1.2 * LineCount);
      if Turned then
        CategoryRoom := Min(Longest * 0.71 + CategorySize, Room.H * 0.4);
      Room.H := Room.H - CategoryRoom;
    end
    else
      Room.H := Room.H - Size * 0.4;
  end;
  if (Room.W < 10) or (Room.H < 10) then Exit;
  Path.Clear;
  Path.Rect(Room.X, Room.Y, Room.W, Room.H);
  FPainter.Fill(FCanvas, Path, PlotBack, Room.X, Room.Y, Room.W, Room.H);
  if IsHorizontal then
  begin
    First := Room.Y;
    Slot := Room.H / Count;
  end
  else
  begin
    First := Room.X;
    Slot := Room.W / Count;
  end;
  { Lines and numbers of the axes }
  for I := 0 to High(Scales[False].Ticks) do
  begin
    X := PlaceOf(Scales[False].Ticks[I], False);
    if Value.HasGrid then
      if IsHorizontal then
        Rule(X, Room.Y, X, Room.Y + Room.H, Value.GridColor)
      else
        Rule(Room.X, X, Room.X + Room.W, X, Value.GridColor);
    if Value.Hidden or Value.HasNoLabels then Continue;
    Text := TickText(Scales[False].Ticks[I], False);
    if IsHorizontal then
      Letters(Text, X, Room.Y + Room.H + Size, Size, Value.Color, 0, Value.Bold)
    else if Value.IsFar and not HasSecond then
      Letters(Text, Room.X + Room.W + Size * 0.5, X, Size, Value.Color, -1, Value.Bold)
    else
      Letters(Text, Room.X - Size * 0.5, X, Size, Value.Color, 1, Value.Bold);
  end;
  if HasSecond and not SecondValue.Hidden and not SecondValue.HasNoLabels and
    not IsHorizontal then
    for I := 0 to High(Scales[True].Ticks) do
      Letters(TickText(Scales[True].Ticks[I], True), Room.X + Room.W + Size * 0.5,
        PlaceOf(Scales[True].Ticks[I], True), PointsToPixels(SecondValue.Size),
        SecondValue.Color, -1, SecondValue.Bold);
  if Drawn then
  begin
    Skip := 1;
    if IsHorizontal then
      while Slot * Skip < CategorySize * 1.1 do
        Inc(Skip)
    else
      while Turned and (Slot * Skip < CategorySize * 1.1) do
        Inc(Skip);
    P := 0;
    while P < Categories.Count do
    begin
      X := SlotOf(P) + Slot / 2;
      Text := Categories[P];
      if IsHorizontal then
      begin
        Text := Shortened(Text, CategoryRoom, CategorySize, Category.Bold);
        Letters(Text, Room.X - CategorySize * 0.5, X, CategorySize, Category.Color, 1,
          Category.Bold);
      end
      else if Turned then
      begin
        Text := Shortened(Text, (CategoryRoom - CategorySize * 0.5) / 0.71, CategorySize,
          Category.Bold);
        FCanvas.Save;
        FCanvas.Move(X + CategorySize * 0.3, Room.Y + Room.H + CategorySize * 0.7);
        FCanvas.Turn(-45);
        Letters(Text, 0, 0, CategorySize, Category.Color, 1, Category.Bold);
        FCanvas.Restore;
      end
      else if LineCount > 1 then
      begin
        Lines := Wrapped(Text, Slot * 0.95, CategorySize, Category.Bold);
        for I := 0 to High(Lines) do
          Letters(Lines[I], X, Room.Y + Room.H + CategorySize * (1 + 1.2 * I), CategorySize,
            Category.Color, 0, Category.Bold);
      end
      else
        Letters(Text, X, Room.Y + Room.H + CategorySize, CategorySize, Category.Color, 0,
          Category.Bold);
      Inc(P, Skip);
    end;
  end;
  { Areas lie behind the bars, and lines in front of them. }
  for P := 0 to Count - 1 do
  begin
    Above[P] := 0;
    Below[P] := 0;
  end;
  for S := 0 to High(Series) do
  begin
    if Series[S].Kind <> ckArea then Continue;
    Points := nil;
    Base := nil;
    for P := 0 to Count - 1 do
    begin
      Amount := NumberAt(S, P);
      if Amount = Unset then
        Amount := 0;
      X := SlotOf(P) + Slot / 2;
      { An area begins at the edge. }
      if Count > 1 then
        X := First + (X - First - Slot / 2) / (Count - 1) * Count;
      Next := Amount;
      Zero := EnsureRange(0, Scales[Series[S].IsSecond].Low, Scales[Series[S].IsSecond].High);
      if Stacks(S) then
      begin
        Zero := Above[P];
        Next := Above[P] + Amount;
        Above[P] := Next;
      end;
      AddPoint(Points, X, PlaceOf(Next, Series[S].IsSecond));
      AddPoint(Base, X, PlaceOf(Zero, Series[S].IsSecond));
    end;
    Path.Clear;
    AddCurve(Path, Points, False);
    for P := Count - 1 downto 0 do
      Path.L(Base[P * 2], Base[P * 2 + 1]);
    Path.Z;
    FPainter.Fill(FCanvas, Path, FillOf(S, -1), Room.X, Room.Y, Room.W, Room.H);
    FPainter.Stroke(FCanvas, Path, Series[S].Stroke);
  end;
  for P := 0 to Count - 1 do
  begin
    Above[P] := 0;
    Below[P] := 0;
  end;
  if IsStacked then
    Bars := Min(Bars, 1);
  if Bars > 0 then
  begin
    Thick := Slot / (Bars - (Bars - 1) * Overlap / 100 + Gap / 100);
    if IsStacked then
      Thick := Slot / (1 + Gap / 100);
    Bar := 0;
    for S := 0 to High(Series) do
    begin
      if Series[S].Kind <> ckBar then Continue;
      Line := Series[S].Stroke;
      for P := 0 to Count - 1 do
      begin
        Amount := NumberAt(S, P);
        if (Amount = Unset) or (Amount = 0) and IsStacked then Continue;
        Zero := EnsureRange(0, Scales[Series[S].IsSecond].Low, Scales[Series[S].IsSecond].High);
        Next := Amount;
        if IsStacked then
          if Amount >= 0 then
          begin
            Zero := Above[P];
            Above[P] := Zero + Amount;
            Next := Above[P];
          end
          else
          begin
            Zero := Below[P];
            Below[P] := Zero + Amount;
            Next := Below[P];
          end;
        Top := PlaceOf(Next, Series[S].IsSecond);
        Bottom := PlaceOf(Zero, Series[S].IsSecond);
        X := Thick * Gap / 200;
        if not IsStacked then
          if Category.Reversed <> IsHorizontal then
            X := X + (Bars - 1 - Bar) * Thick * (1 - Overlap / 100)
          else
            X := X + Bar * Thick * (1 - Overlap / 100);
        X := X + SlotOf(P);
        Path.Clear;
        if IsHorizontal then
        begin
          Path.Rect(Min(Top, Bottom), X, Abs(Top - Bottom), Thick);
          FPainter.Fill(FCanvas, Path, FillOf(S, P), Min(Top, Bottom), X, Abs(Top - Bottom),
            Thick);
        end
        else
        begin
          Path.Rect(X, Min(Top, Bottom), Thick, Abs(Top - Bottom));
          FPainter.Fill(FCanvas, Path, FillOf(S, P), X, Min(Top, Bottom), Thick,
            Abs(Top - Bottom));
        end;
        FPainter.Stroke(FCanvas, Path, Line);
        Text := LabelOf(S, P, 0);
        if Text = '' then Continue;
        CategorySize := PointsToPixels(TextSize);
        if Series[S].Labels.Size > 0 then
          CategorySize := PointsToPixels(Series[S].Labels.Size);
        if IsStacked then
          Y := (Top + Bottom) / 2
        else if IsHorizontal then
          Y := Top + (CategorySize * 0.4 + WidthOf(Text, CategorySize) / 2) * Sign(Top - Bottom)
        else if Amount < 0 then
          Y := Top + CategorySize * 0.75
        else
          Y := Top - CategorySize * 0.75;
        if IsHorizontal then
          Letters(Text, Y, X + Thick / 2, CategorySize, LabelColor(S), 0)
        else
          Letters(Text, X + Thick / 2, Y, CategorySize, LabelColor(S), 0);
      end;
      Inc(Bar);
    end;
  end;
  { The line that the bars stand on }
  if not Category.Hidden and not Category.HasNoLine and Category.Given then
  begin
    X := PlaceOf(EnsureRange(0, Scales[False].Low, Scales[False].High), False);
    if IsHorizontal then
      Rule(X, Room.Y, X, Room.Y + Room.H, Category.LineColor)
    else
      Rule(Room.X, X, Room.X + Room.W, X, Category.LineColor);
  end;
  for S := 0 to High(Series) do
  begin
    if Series[S].Kind <> ckLine then Continue;
    Points := nil;
    Path.Clear;
    for P := 0 to Count do
    begin
      Amount := Unset;
      if P < Count then
        Amount := NumberAt(S, P);
      if Amount = Unset then
      begin
        { A gap in the numbers is a gap in the line. }
        AddCurve(Path, Points, Series[S].Smooth);
        Points := nil;
        Continue;
      end;
      if Stacks(S) then
      begin
        Below[P] := Below[P] + Amount;
        Amount := Below[P];
      end;
      AddPoint(Points, SlotOf(P) + Slot / 2, PlaceOf(Amount, Series[S].IsSecond));
      if Series[S].HasMarks then
        Mark(Points[High(Points) - 1], Points[High(Points)], 3.5, MarkColor(S));
      Text := LabelOf(S, P, 0);
      if Text <> '' then
        Letters(Text, Points[High(Points) - 1], Points[High(Points)] - Size, Size, LabelColor(S),
          0);
    end;
    FCanvas.StrokePath(Path, LineOf(S));
  end;
end;

{ Points and bubbles }

procedure TSlideChart.DrawPoints(Room: TChartArea);
var
  S, P, I: Integer;
  Lowest, Highest, Size, Room2, X, Y, Biggest, Radius: Double;
  Down, Side: TChartScale;
  Points: TDoubles;
  Path: TSlidePath;

  function AcrossOf(Series, Point: Integer): Double;
  begin
    Result := Point + 1;
    if Point <= High(Self.Series[Series].Across) then
      Result := Self.Series[Series].Across[Point];
  end;

  function ScaleOf(const Axis: TChartAxis; IsAcross: Boolean; MaxCount: Integer): TChartScale;
  var
    A, B: Integer;
    Number: Double;
  begin
    Lowest := 0;
    Highest := 0;
    for A := 0 to High(Series) do
      for B := 0 to High(Series[A].Values) do
      begin
        if IsAcross then
          Number := AcrossOf(A, B)
        else
          Number := Series[A].Values[B];
        if Number = Unset then Continue;
        Lowest := Min(Lowest, Number);
        Highest := Max(Highest, Number);
      end;
    Result := ChartScale(Lowest, Highest, Axis.Low, Axis.High, Axis.Step, MaxCount);
  end;

  function PlaceX(Number: Double): Double;
  begin
    Result := Room.X + (Number - Side.Low) / (Side.High - Side.Low) * Room.W;
  end;

  function PlaceY(Number: Double): Double;
  begin
    Result := Room.Y + Room.H - (Number - Down.Low) / (Down.High - Down.Low) * Room.H;
  end;

begin
  Size := PointsToPixels(Max(Value.Size, 1));
  if not Value.Given then
    Size := PointsToPixels(TextSize);
  Down := ScaleOf(Value, False, EnsureRange(Floor(Room.H / (Size * 1.75)), 3, 10));
  Side := ScaleOf(Category, True, EnsureRange(Floor(Room.W / (Size * 4)), 3, 10));
  if Value.Title <> '' then
  begin
    UpLetters(Value.Title, Room.X + Size * 0.6, Room.Y + Room.H / 2, Size, Value.Color, True);
    Room.X := Room.X + Size * 1.6;
    Room.W := Room.W - Size * 1.6;
  end;
  if Category.Title <> '' then
  begin
    Letters(Category.Title, Room.X + Room.W / 2, Room.Y + Room.H - Size * 0.6, Size,
      Category.Color, 0, True);
    Room.H := Room.H - Size * 1.6;
  end;
  Room2 := 0;
  if not Value.Hidden then
    for I := 0 to High(Down.Ticks) do
      Room2 := Max(Room2, WidthOf(ChartNumber(Down.Ticks[I], Value.Format), Size));
  Room.X := Room.X + Room2 + Size * 0.6;
  Room.W := Room.W - Room2 - Size * 1.4;
  Room.Y := Room.Y + Size * 0.6;
  Room.H := Room.H - Size * 2.2;
  if (Room.W < 10) or (Room.H < 10) then Exit;
  Path.Clear;
  Path.Rect(Room.X, Room.Y, Room.W, Room.H);
  FPainter.Fill(FCanvas, Path, PlotBack, Room.X, Room.Y, Room.W, Room.H);
  for I := 0 to High(Down.Ticks) do
  begin
    Y := PlaceY(Down.Ticks[I]);
    if Value.HasGrid then
      Rule(Room.X, Y, Room.X + Room.W, Y, Value.GridColor);
    if not Value.Hidden then
      Letters(ChartNumber(Down.Ticks[I], Value.Format), Room.X - Size * 0.5, Y, Size, Value.Color,
        1);
  end;
  for I := 0 to High(Side.Ticks) do
  begin
    X := PlaceX(Side.Ticks[I]);
    if Category.HasGrid then
      Rule(X, Room.Y, X, Room.Y + Room.H, Category.GridColor);
    if not Category.Hidden then
      Letters(ChartNumber(Side.Ticks[I], Category.Format), X, Room.Y + Room.H + Size, Size,
        Category.Color, 0);
  end;
  if not Category.HasNoLine then
  begin
    Y := PlaceY(EnsureRange(0, Down.Low, Down.High));
    Rule(Room.X, Y, Room.X + Room.W, Y, Category.LineColor);
  end;
  if not Value.HasNoLine then
  begin
    X := PlaceX(EnsureRange(0, Side.Low, Side.High));
    Rule(X, Room.Y, X, Room.Y + Room.H, Value.LineColor);
  end;
  Biggest := 0;
  for S := 0 to High(Series) do
    for P := 0 to High(Series[S].Sizes) do
      Biggest := Max(Biggest, Series[S].Sizes[P]);
  for S := 0 to High(Series) do
  begin
    Points := nil;
    for P := 0 to High(Series[S].Values) do
    begin
      if (Series[S].Values[P] = Unset) or (AcrossOf(S, P) = Unset) then Continue;
      X := PlaceX(AcrossOf(S, P));
      Y := PlaceY(Series[S].Values[P]);
      if Series[S].Kind = ckBubble then
      begin
        Radius := 0;
        if (P <= High(Series[S].Sizes)) and (Series[S].Sizes[P] > 0) and (Biggest > 0) then
          Radius := Sqrt(Series[S].Sizes[P] / Biggest) * Min(Room.W, Room.H) / 8;
        Path.Clear;
        Path.Ellipse(X, Y, Radius, Radius);
        if Radius > 0 then
          FPainter.Fill(FCanvas, Path, FillOf(S, P), X - Radius, Y - Radius, 2 * Radius,
            2 * Radius);
      end
      else
        AddPoint(Points, X, Y);
      if LabelOf(S, P, 0) <> '' then
        Letters(LabelOf(S, P, 0), X, Y - Size, Size, LabelColor(S), 0);
    end;
    Path.Clear;
    AddCurve(Path, Points, Series[S].Smooth);
    FCanvas.StrokePath(Path, LineOf(S));
    if Series[S].HasMarks then
      for P := 0 to Length(Points) div 2 - 1 do
        Mark(Points[P * 2], Points[P * 2 + 1], 3.5, MarkColor(S));
  end;
end;

{ Nets }

procedure TSlideChart.DrawNet(Room: TChartArea);
var
  Count, S, P, I: Integer;
  X, Y, Radius, Size, Angle, Highest: Double;
  Scale: TChartScale;
  Path: TSlidePath;
  Points: TDoubles;
  Pen: TSlidePen;
  Fill: TSlideFill;

  procedure PlaceOf(Point: Integer; Part: Double; out AX, AY: Double);
  begin
    Angle := Point / Count * 2 * Pi - Pi / 2;
    AX := X + Radius * Part * Cos(Angle);
    AY := Y + Radius * Part * Sin(Angle);
  end;

  procedure AddAt(Point: Integer; Part: Double);
  var
    AX, AY: Double;
  begin
    PlaceOf(Point, Part, AX, AY);
    AddPoint(Points, AX, AY);
  end;

begin
  Count := Categories.Count;
  Highest := 0;
  for S := 0 to High(Series) do
  begin
    Count := Max(Count, Length(Series[S].Values));
    for P := 0 to High(Series[S].Values) do
      if Series[S].Values[P] <> Unset then
        Highest := Max(Highest, Series[S].Values[P]);
  end;
  if Count < 3 then Exit;
  Size := PointsToPixels(TextSize);
  X := Room.X + Room.W / 2;
  Y := Room.Y + Room.H / 2;
  Radius := Min(Room.W, Room.H) / 2 - Size * 1.6;
  if Radius < 5 then Exit;
  Scale := ChartScale(0, Highest, Value.Low, Value.High, Value.Step,
    EnsureRange(Floor(Radius / (Size * 1.2)), 2, 8));
  Pen := Default(TSlidePen);
  Pen.Color := Value.GridColor;
  if Pen.Color = NoColor then
    Pen.Color := $FFD9D9D9;
  Pen.Width := 1;
  for I := 1 to High(Scale.Ticks) do
  begin
    Points := nil;
    for P := 0 to Count - 1 do
      AddAt(P, (Scale.Ticks[I] - Scale.Low) / (Scale.High - Scale.Low));
    Path.Clear;
    Path.Polygon(Points);
    FCanvas.StrokePath(Path, Pen);
  end;
  for P := 0 to Count - 1 do
  begin
    Points := nil;
    AddAt(P, 1);
    Rule(X, Y, Points[0], Points[1], Pen.Color);
    if P >= Categories.Count then Continue;
    AddAt(P, 1 + Size * 0.9 / Radius);
    if Abs(Points[2] - X) < 1 then
      Letters(Categories[P], Points[2], Points[3], Size, TextColor, 0)
    else
      Letters(Categories[P], Points[2], Points[3], Size, TextColor, -Sign(Points[2] - X));
  end;
  for S := 0 to High(Series) do
  begin
    Points := nil;
    for P := 0 to Count - 1 do
      if (P > High(Series[S].Values)) or (Series[S].Values[P] = Unset) then
        AddAt(P, 0)
      else
        AddAt(P, EnsureRange((Series[S].Values[P] - Scale.Low) / (Scale.High - Scale.Low), 0, 1));
    Path.Clear;
    Path.Polygon(Points);
    if IsFilledNet then
    begin
      Fill := FillOf(S, -1);
      FPainter.Fill(FCanvas, Path, Fill, X - Radius, Y - Radius, 2 * Radius, 2 * Radius);
    end
    else
      FCanvas.StrokePath(Path, LineOf(S));
    if Series[S].HasMarks then
      for P := 0 to Count - 1 do
        Mark(Points[P * 2], Points[P * 2 + 1], 3.5, MarkColor(S));
  end;
  if not Value.Hidden and not Value.HasNoLabels then
    for I := 0 to High(Scale.Ticks) do
      Letters(ChartNumber(Scale.Ticks[I], Value.Format), X - Size * 0.3, Y - Radius *
        (Scale.Ticks[I] - Scale.Low) / (Scale.High - Scale.Low), Size * 0.9, TextColor, 1);
end;

end.
