{ The tests of the engine for presentations. The golden cases hold what the original engine makes
  of slides: see golden-slide.ts. Run with run.sh. With a folder as the second parameter, the
  presentations that the tests change are written there. }
program SlideTests;

{$mode objfpc}{$H+}

uses
  {$ifdef unix}cwstring, {$endif}Classes, SysUtils, Math, Office.Json, Office.ZipArchive,
  Office.Drawio.Xml, Office.Slide.Shapes,
  Office.Slide.Theme, Office.Slide.TableStyle, Office.Slide.Reader, Office.Slide.Text,
  Office.Slide.Scene, Office.Slide.Nodes, Office.Slide.Document;

var
  Checks, Failures: Integer;
  Root, OutFolder: string;
  Metrics: TRoughMetrics;
  { Of the golden cases, with groups and pictures }
  GroupsDeck: TBytes;
  Plain: TFormatSettings;

procedure Fail(const What, Wanted, Got: string);
begin
  Inc(Failures);
  if Failures > 60 then Exit;
  WriteLn('FAILED ', What);
  WriteLn('  wanted ', Copy(Wanted, 1, 400));
  WriteLn('  got    ', Copy(Got, 1, 400));
end;

procedure Check(const What, Wanted, Got: string);
begin
  Inc(Checks);
  if Wanted <> Got then
    Fail(What, Wanted, Got);
end;

procedure Expect(const What: string; Value: Boolean);
begin
  Check(What, 'True', BoolToStr(Value, True));
end;

{ The same words, and numbers that hardly differ }
function IsClose(const Wanted, Got: string; Room: Double): Boolean;
var
  A, B: TStringArray;
  I: Integer;
  X, Y: Double;
begin
  if Wanted = Got then
    Exit(True);
  A := Wanted.Split([' ']);
  B := Got.Split([' ']);
  Result := Length(A) = Length(B);
  for I := 0 to High(A) do
    if Result and (A[I] <> B[I]) then
      Result := TryStrToFloat(A[I], X, Plain) and TryStrToFloat(B[I], Y, Plain) and
        (Abs(X - Y) <= Room);
end;

procedure CheckClose(const What, Wanted, Got: string; Room: Double = 0.03);
begin
  Inc(Checks);
  if not IsClose(Wanted, Got, Room) then
    Fail(What, Wanted, Got);
end;

function Num(Value: Double): string;
begin
  Result := FloatToStrF(Value, ffFixed, 18, 3, Plain);
  while Result[Length(Result)] = '0' do
    SetLength(Result, Length(Result) - 1);
  if Result[Length(Result)] = '.' then
    SetLength(Result, Length(Result) - 1);
  if Result = '-0' then
    Result := '0';
end;

function Nums(const Values: array of Double): string;
var
  Value: Double;
begin
  Result := '';
  for Value in Values do
    Result := Result + ' ' + Num(Value);
  Delete(Result, 1, 1);
end;

function Flag(Value: Boolean): string;
begin
  Result := IntToStr(Ord(Value));
end;

function PathText(const Path: TSlidePath): string;
const
  Verbs: array[TPathVerb] of string = (' M', ' L', ' C', ' Z');
  Counts: array[TPathVerb] of Integer = (2, 2, 6, 0);
var
  I, K, At: Integer;
begin
  Result := '';
  At := 0;
  for I := 0 to High(Path.Verbs) do
  begin
    Result := Result + Verbs[Path.Verbs[I]];
    for K := 1 to Counts[Path.Verbs[I]] do
    begin
      Result := Result + ' ' + Num(Path.Points[At]);
      Inc(At);
    end;
  end;
  Delete(Result, 1, 1);
end;

function Hex(Color: TSlideColor): string;
begin
  Result := '-';
  if Color <> NoColor then
    Result := IntToHex(Color, 8);
end;

function FillText(const Fill: TSlideFill): string;
var
  Stop: TGradientStop;
  Path: string;
begin
  case Fill.Kind of
    fkSolid: Result := 'solid ' + Hex(Fill.Color);
    fkGradient:
      begin
        Path := Fill.Path;
        if Path = '' then
          Path := '- 0.5 0.5'
        else
          Path := Path + ' ' + Nums([Fill.CenterX, Fill.CenterY]);
        Result := 'gradient ' + Num(Fill.Angle) + ' ' + Flag(Fill.Scaled) + ' ' + Path;
        for Stop in Fill.Stops do
          Result := Result + ' ' + Num(Stop.Pos) + ' ' + Hex(Stop.Color);
      end;
    fkPicture:
      if Fill.IsTiled then
        Result := 'picture tile ' + Num(Fill.Alpha)
      else
        Result := 'picture stretch ' + Num(Fill.Alpha);
    fkPattern: Result := 'pattern ' + Fill.Pattern + ' ' + Hex(Fill.Color) + ' ' + Hex(Fill.Back);
  else
    Result := 'none';
  end;
end;

function StrokeText(const Stroke: TSlideStroke): string;
begin
  if not Stroke.IsDrawn then
    Exit('none');
  Result := Trim(Hex(Stroke.Color) + ' ' + Num(StrokeWidth(Stroke)) + ' dash ' +
    Nums(DashesOf(Stroke.Dash, StrokeWidth(Stroke))));
end;

procedure DescribeText(const Text: TTextLayout; Out_: TStrings);
var
  L, R: Integer;
  Vertical: string;
begin
  Vertical := Text.Vertical;
  if Vertical = '' then
    Vertical := '-';
  Out_.Add('text ' + Nums([Text.FontScale, Text.ContentHeight, Text.Insets.Left, Text.Insets.Top,
    Text.Insets.Right, Text.Insets.Bottom]) + ' ' + Vertical);
  for L := 0 to High(Text.Lines) do
  begin
    Out_.Add('line ' + Nums([Text.Lines[L].Top, Text.Lines[L].Height]));
    for R := 0 to High(Text.Lines[L].Runs) do
      with Text.Lines[L].Runs[R] do
        Out_.Add('run ' + Nums([X, Baseline, Width, Style.Size]) + ' ' + Flag(Style.Bold) +
          Flag(Style.Italic) + Flag(Underline <> '') + Flag(Strike <> '') + Flag(IsBullet) + ' ' +
          IntToStr(Turn) + ' ' + Hex(Color) + ' ' + Hex(Highlight) + ' ' + QuoteJson(Text));
  end;
end;

procedure DescribeNode(Node: TSceneNode; Out_: TStrings);
const
  Kinds: array[TSlideItemKind] of string = ('shape', 'picture', 'group', 'table', 'chart',
    'frame', 'hidden');
  Sides: array[0..3] of TTableEdge = (teBottom, teLeft, teRight, teTop);
  EdgeNames: array[0..3] of string = ('b', 'l', 'r', 't');
var
  I, K: Integer;
  Item: TSlideItem;
  Fill: string;
begin
  Item := Node.Item;
  Out_.Add('node ' + Kinds[Item.Kind] + ' ' + Flag(Node.IsDecoration) + ' ' + Nums([Node.Box.X,
    Node.Box.Y, Node.Box.W, Node.Box.H, Node.Box.Rotation]) + ' ' + Flag(Node.Box.FlipH) +
    Flag(Node.Box.FlipV));
  if Item.Kind = ikShape then
  begin
    Fill := FillText(Node.Fill);
    if Node.IsLine then
      Fill := 'none';
    Out_.Add('fill ' + Fill);
    Out_.Add('stroke ' + StrokeText(Node.Stroke));
    with Item.Shadow do
      if Color <> NoColor then
        Out_.Add('shadow ' + Hex(Color) + ' ' + Nums([EmuToPixels(Blur), EmuToPixels(Distance) *
          Cos(DegToRad(Angle)), EmuToPixels(Distance) * Sin(DegToRad(Angle))]) + ' ' +
          Flag(Inner));
    if Item.Glow.Color <> NoColor then
      Out_.Add('glow ' + Hex(Item.Glow.Color) + ' ' + Num(EmuToPixels(Item.Glow.Radius)));
    if Item.SoftEdge > 0 then
      Out_.Add('soft ' + Num(EmuToPixels(Item.SoftEdge)));
    if Node.IsLine then
    begin
      Out_.Add('points ' + Nums(Node.Line));
      if Item.Stroke.Head.Kind <> '' then
        Out_.Add('head ' + Item.Stroke.Head.Kind + ' ' + Nums([Node.HeadWidth, Node.HeadLength]));
      if Item.Stroke.Tail.Kind <> '' then
        Out_.Add('tail ' + Item.Stroke.Tail.Kind + ' ' + Nums([Node.TailWidth, Node.TailLength]));
    end
    else if Item.HasCustom then
      Out_.Add('path ' + PathText(Node.Paths.Path) + ' / ' + PathText(Node.Paths.FillPath) +
        ' / ' + PathText(Node.Paths.StrokePath));
    if Node.HasText then
      DescribeText(Node.Text, Out_);
  end;
  if Item.Kind = ikPicture then
  begin
    Out_.Add('crop ' + Nums([Item.Crop.Left, Item.Crop.Top, Item.Crop.Right, Item.Crop.Bottom]) +
      ' ' + Num(Item.Opacity));
    Out_.Add('stroke ' + StrokeText(Node.Stroke));
  end;
  for I := 0 to Node.Count - 1 do
    DescribeNode(Node[I], Out_);
  for I := 0 to High(Node.Cells) do
    with Node.Cells[I] do
    begin
      Out_.Add('cell ' + IntToStr(Row) + ' ' + IntToStr(Index) + ' ' + Nums([X, Y, W, H]));
      Out_.Add('fill ' + FillText(Node.Cells[I].Fill));
      for K := 0 to 3 do
        if Node.Cells[I].Edges[Sides[K]].IsDrawn then
          Out_.Add('edge ' + EdgeNames[K] + ' ' + StrokeText(Node.Cells[I].Edges[Sides[K]]));
      if Text.Lines <> nil then
        DescribeText(Text, Out_);
    end;
end;

function SceneOf(Document: TSlideDocument; Index: Integer): TScene;
begin
  Result := TScene.Create(EmuToPixels(Document.Width), EmuToPixels(Document.Height),
    Document[Index].Back, Metrics);
  Result.Add(Document[Index].Decorations, True);
  Result.Add(Document[Index].Items, False);
end;

procedure DescribeSlide(Document: TSlideDocument; Index: Integer; Out_: TStrings);
var
  Scene: TScene;
  I: Integer;
begin
  Scene := SceneOf(Document, Index);
  try
    Out_.Add('slide ' + Nums([Scene.Width, Scene.Height]) + ' ' + Flag(Document[Index].IsHidden) +
      ' ' + Flag(Document[Index].HasOwnBack));
    Out_.Add('back ' + FillText(Document[Index].Back));
    for I := 0 to Scene.Count - 1 do
      DescribeNode(Scene[I], Out_);
  finally
    Scene.Free;
  end;
end;

function ReadBytes(const Name: string): TBytes;
var
  Stream: TMemoryStream;
begin
  Result := nil;
  Stream := TMemoryStream.Create;
  try
    Stream.LoadFromFile(Name);
    SetLength(Result, Stream.Size);
    if Stream.Size > 0 then
      Move(Stream.Memory^, Result[0], Stream.Size);
  finally
    Stream.Free;
  end;
end;

function SameBytes(const A, B: TBytes): Boolean;
begin
  Result := (Length(A) = Length(B)) and ((A = nil) or CompareMem(@A[0], @B[0], Length(A)));
end;

function ReadAdjustsOf(Value: TJson): TSlideAdjusts;
var
  I: Integer;
begin
  Result := nil;
  for I := 0 to Value.Count - 1 do
    SetAdjust(Result, Value.Keys[I], Value[I].AsNumber);
end;

procedure CheckPreset(Input, Output: TJson);
var
  What, Name, Kind: string;
  Paths: TPresetPaths;
  Points: TDoubles;
  Adjusts: TSlideAdjusts;
  W, H: Double;
begin
  Name := Input[0].AsString;
  W := Input[1].AsNumber;
  H := Input[2].AsNumber;
  Adjusts := ReadAdjustsOf(Input[3]);
  What := 'preset ' + Input.ToText;
  Kind := Output[0].AsString;
  Points := PresetPolygon(Name, W, H, Adjusts);
  Check(What, BoolToStr(Kind = 'polygon', True), BoolToStr(Points <> nil, True));
  if Kind = 'polygon' then
    CheckClose(What, Output[1].AsString, Nums(Points))
  else if Points = nil then
  begin
    Check(What, BoolToStr(Kind = 'path', True), BoolToStr(PresetPath(Name, W, H, Adjusts, Paths),
      True));
    if Kind <> 'path' then Exit;
    CheckClose(What, Output[1].AsString, PathText(Paths.Path));
    CheckClose(What + ' fill', Output[2].AsString, PathText(Paths.FillPath));
    CheckClose(What + ' stroke', Output[3].AsString, PathText(Paths.StrokePath));
  end;
end;

procedure CheckConnector(Input, Output: TJson);
var
  Points: TDoubles;
begin
  Points := ConnectorPoints(Input[0].AsString, Input[1].AsNumber, Input[2].AsNumber,
    Input[3].AsBoolean, Input[4].AsBoolean, ReadAdjustsOf(Input[5]));
  CheckClose('connector ' + Input.ToText, Output[0].AsString, Nums(Points));
  CheckClose('curve ' + Input.ToText, Output[1].AsString, Nums(ConnectorCurve(Points)));
end;

procedure CheckDeck(const Name: string; const Bytes: TBytes; Output: TJson);
var
  Document: TSlideDocument;
  I, K, Shown: Integer;
  Got: TStringList;
  What: string;
begin
  Document := TSlideDocument.Create(Bytes);
  Got := TStringList.Create;
  try
    Check(Name + ' slides', IntToStr(Output.Count), IntToStr(Document.SlideCount));
    for I := 0 to Min(Output.Count, Document.SlideCount) - 1 do
    begin
      Got.Clear;
      DescribeSlide(Document, I, Got);
      What := Name + ' slide ' + IntToStr(I + 1);
      { What follows a line that is missing differs too, so a few are enough. }
      Shown := 0;
      for K := 0 to Min(Output[I].Count, Got.Count) - 1 do
      begin
        Inc(Checks);
        if (Shown < 3) and not IsClose(Output[I][K].AsString, Got[K], 0.03) then
        begin
          Fail(What + ' line ' + IntToStr(K), Output[I][K].AsString, Got[K]);
          Inc(Shown);
        end;
      end;
      Check(What + ' lines', IntToStr(Output[I].Count), IntToStr(Got.Count));
    end;
    Expect(Name + ' unchanged', SameBytes(Bytes, Document.Save));
  finally
    Got.Free;
    Document.Free;
  end;
end;

procedure RunGolden(const FileName: string);
var
  Lines: TStringList;
  I, At: Integer;
  Line, Input, Output: TJson;
  Bytes: TBytes;
  Text: string;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(FileName);
    for I := 0 to Lines.Count - 1 do
    begin
      Line := TJson.Parse(Lines[I]);
      try
        Input := Line.Find('in');
        Output := Line.Find('out');
        case Line.Find('op').AsString of
          'preset': CheckPreset(Input, Output);
          'connector': CheckConnector(Input, Output);
          'number':
            Check('number ' + Input.ToText, Output.AsString,
              NumberSign(Round(Input[0].AsNumber), Input[1].AsString));
          'file': CheckDeck(Input.AsString, ReadBytes(Root + '/' + Input.AsString), Output);
          'deck':
            begin
              Text := Input.AsString;
              At := Pos(':', Text);
              if DecodeBase64(Copy(Text, At + 1, MaxInt), Bytes) then
              begin
                CheckDeck(Copy(Text, 1, At - 1), Bytes, Output);
                if Copy(Text, 1, At - 1) = 'lines and groups' then
                  GroupsDeck := Bytes;
              end;
            end;
        end;
      finally
        Line.Free;
      end;
    end;
  finally
    Lines.Free;
  end;
end;

{ Changing presentations }

procedure WriteBytes(const Name: string; const Data: TBytes);
var
  Stream: TFileStream;
begin
  if OutFolder = '' then Exit;
  Stream := TFileStream.Create(OutFolder + '/' + Name, fmCreate);
  try
    if Data <> nil then
      Stream.WriteBuffer(Data[0], Length(Data));
  finally
    Stream.Free;
  end;
end;

function SlidesText(Document: TSlideDocument): string;
var
  Lines: TStringList;
  I: Integer;
begin
  Lines := TStringList.Create;
  try
    for I := 0 to Document.SlideCount - 1 do
      DescribeSlide(Document, I, Lines);
    Result := Lines.Text;
  finally
    Lines.Free;
  end;
end;

{ A file that is written and read again shows the same. }
procedure CheckSaved(const Name: string; Document: TSlideDocument);
var
  Again: TSlideDocument;
  Bytes: TBytes;
begin
  Bytes := Document.Save;
  WriteBytes(Name + '.pptx', Bytes);
  Again := TSlideDocument.Create(Bytes);
  try
    Check(Name + ' read again', SlidesText(Document), SlidesText(Again));
  finally
    Again.Free;
  end;
end;

function OpenFixture(const Name: string): TSlideDocument;
begin
  Result := TSlideDocument.Create(ReadBytes(Root + '/packages/pptx-engine/tests/fixtures/' +
    Name));
  Result.Metrics := Metrics;
end;

function NewDocument: TSlideDocument;
begin
  Result := TSlideDocument.CreateNew;
  Result.Metrics := Metrics;
end;

function TextAt(Document: TSlideDocument): string;
var
  Body: TSlideBody;
begin
  Result := '';
  if Document.BodyAt(Document.Caret, Body) then
    Result := Body.Text;
end;

procedure MoveTo(Document: TSlideDocument; Para, Offset: Integer; Extend: Boolean = False);
begin
  Document.SetCaret(TextPlace(Document.Caret.Item, Para, Offset, Document.Caret.Row,
    Document.Caret.Cell), Extend);
end;

procedure TestTyping;
var
  Document: TSlideDocument;
  Change: TRunChange;
  Paras: TParaChange;
  Run: TSlideRun;
  Para: TSlideParagraph;
  Anchor: string;
  Height: Double;
begin
  Document := NewDocument;
  try
    Expect('new is not modified', not Document.Modified);
    Check('new has a slide', '1', IntToStr(Document.SlideCount));
    Document.AddTextBox(1000000, 1000000, 3000000, 400000);
    Expect('modified', Document.Modified);
    Expect('caret in the box', Document.HasCaret);
    Height := Document.SelectedItem.Height;
    Document.TypeText('안');
    Document.TypeText('녕');
    Document.TypeText(' ');
    Document.TypeText('세상');
    Check('typed', '안녕 세상', TextAt(Document));
    Document.TypeText(#10'둘째 줄'#11'셋째');
    Check('typed lines', '안녕 세상'#10'둘째 줄'#10'셋째', TextAt(Document));
    Expect('the box grows', Document.SelectedItem.Height > Height * 2);
    Document.Undo;
    Document.Undo;
    Check('letters are one step', '', TextAt(Document));
    Document.Redo;
    Document.Redo;
    Check('again', '안녕 세상'#10'둘째 줄'#10'셋째', TextAt(Document));
    { A look for a part }
    MoveTo(Document, 0, 3);
    MoveTo(Document, 0, 6, True);
    Check('selected', '녕', Document.SelectedText);
    Change := NoRunChange;
    Change.Switches[rsBold] := tsYes;
    Change.Size := 30;
    Change.Color := $FF00AA00;
    Change.Font := '맑은 고딕';
    Document.FormatText(Change);
    Expect('look', Document.LookOf(Run, Para, Anchor));
    Expect('bold', Run.Bold and (Run.Size = 30) and (Run.Color = $FF00AA00) and
      (Run.Font = '맑은 고딕'));
    Check('text after the look', '안녕 세상'#10'둘째 줄'#10'셋째', TextAt(Document));
    MoveTo(Document, 0, 3);
    Document.LookOf(Run, Para, Anchor);
    Expect('not bold before', not Run.Bold);
    { A look for what is typed next }
    Change := NoRunChange;
    Change.Switches[rsItalic] := tsYes;
    Document.FormatText(Change);
    Document.LookOf(Run, Para, Anchor);
    Expect('italic soon', Run.Italic);
    Document.TypeText('x<&>');
    Document.LookOf(Run, Para, Anchor);
    Check('italic letters', 'x<&>', Run.Text);
    Expect('italic', Run.Italic);
    Document.TypeText('y');
    Document.LookOf(Run, Para, Anchor);
    Check('letters go on', 'x<&>y', Run.Text);
    { Taking letters away }
    Document.Erase(False, False);
    Document.Erase(False, False);
    Check('back', '안x<&녕 세상'#10'둘째 줄'#10'셋째', TextAt(Document));
    MoveTo(Document, 1, 0);
    Document.Erase(False, False);
    Check('joined', '안x<&녕 세상둘째 줄'#10'셋째', TextAt(Document));
    Document.Erase(True, True);
    Check('a word ahead', '안x<&녕 세상줄'#10'셋째', TextAt(Document));
    Document.Undo;
    Check('taken back', '안x<&녕 세상'#10'둘째 줄'#10'셋째', TextAt(Document));
    { Over paragraphs }
    MoveTo(Document, 0, 3);
    MoveTo(Document, 1, 7, True);
    Document.TypeText('-');
    Check('replaced', '안-줄'#10'셋째', TextAt(Document));
    { Paragraphs }
    Paras := NoParaChange;
    Paras.Bullet := bkChar;
    Paras.BulletText := '•';
    Paras.Align := saCenter;
    Paras.LinePercent := 150;
    Paras.HasBefore := True;
    Paras.Before := 6;
    Document.FormatParagraphs(Paras);
    Document.LookOf(Run, Para, Anchor);
    Expect('a bullet', (Para.Look.Bullet.Kind = bkChar) and (Para.Look.Align = saCenter) and
      (Para.Look.LinePercent = 150) and (Para.Look.BeforePoints = 6));
    MoveTo(Document, 0, 0);
    Document.Erase(False, False);
    Document.LookOf(Run, Para, Anchor);
    Expect('the bullet goes first', Para.Look.Bullet.Kind = bkNone);
    Paras := NoParaChange;
    Paras.LevelStep := 1;
    Document.FormatParagraphs(Paras);
    Document.LookOf(Run, Para, Anchor);
    Check('deeper', '1', IntToStr(Para.Level));
    Document.SetTextAnchor('b');
    Document.LookOf(Run, Para, Anchor);
    Check('anchor', 'b', Anchor);
    CheckSaved('typing', Document);
    while Document.CanUndo do
      Document.Undo;
    Expect('nothing is left', not Document.Modified);
    Check('no items', '0', IntToStr(Document[0].Items.Count));
  finally
    Document.Free;
  end;
end;

procedure TestItems;
var
  Document: TSlideDocument;
  Item: TSlideItem;
  First, Second: TNodePath;
  Before, Text: string;
  Picture: TBytes;
begin
  Document := NewDocument;
  try
    Document.AddShape('rect', 1000000, 1000000, 2000000, 1000000);
    First := Document.Selected[0];
    Document.AddShape('ellipse', 5000000, 3000000, 1000000, 1000000);
    Second := Document.Selected[0];
    Check('two shapes', '2', IntToStr(Document[0].Items.Count));
    Document.SetFill($80FF0000);
    Expect('fill', Document.SelectedItem.Fill.Color = $80FF0000);
    Document.SetStroke($FF0000FF, 38100, 'dash');
    with Document.SelectedItem.Stroke do
      Expect('stroke', (Color = $FF0000FF) and (Width = 38100) and (Dash = 'dash'));
    Document.ClearStroke;
    Expect('no stroke', not Document.SelectedItem.Stroke.IsDrawn);
    Document.SetFill(NoColor);
    Expect('no fill', not Document.SelectedItem.Fill.IsDrawn);
    { A frame }
    Document.SetFrame(Second, 4000000, 2000000, 1500000, 500000, 405, True, False);
    Item := Document.SelectedItem;
    Expect('frame', (Item.X = 4000000) and (Item.Width = 1500000) and (Item.Rotation = 45) and
      Item.FlipH and not Item.FlipV);
    { Connectors follow. }
    Document.AddShape('straightConnector1', 3000000, 1500000, 1000000, 750000);
    Check('a line', 'straightConnector1', Document.SelectedItem.Preset);
    { Groups }
    Document.Select(First);
    Document.Select(Second, True);
    Text := SlidesText(Document);
    Document.Group;
    Item := Document.SelectedItem;
    Expect('a group', (Item <> nil) and (Item.Kind = ikGroup) and (Item.Count = 2));
    Expect('its frame', (Item.X = 1000000) and (Item.Width = 4500000));
    Document.SetFrame(Item.Path, 2000000, 1000000, 9000000, 1500000, 0, False, False);
    Item := Document.SelectedItem;
    Document.Select(Item[0].Path);
    Expect('inside of a group', Document.SelectedItem <> nil);
    Document.MoveSelected(200000, 0);
    Expect('half as far in a group', Document.SelectedItem.X = 1100000);
    Document.Undo;
    Document.Undo;
    Document.Select(Document[0].Items[0].Path);
    Document.Ungroup;
    Check('two again', '2', IntToStr(Length(Document.Selected)));
    Item := Document[0].Find(Document.Selected[1]);
    Expect('the same frame', (Abs(Item.X - 4000000) < 2) and (Abs(Item.Width - 1500000) < 2) and
      (Abs(Item.Rotation - 45) < 0.001) and Item.FlipH);
    { Aligned }
    Document.AlignSelected(aiTop);
    Expect('aligned', Document[0].Find(Document.Selected[0]).Y =
      Document[0].Find(Document.Selected[1]).Y);
    Document.Select(Document.Selected[0]);
    Document.AlignSelected(aiRight);
    Expect('at the right', Document.SelectedItem.X + Document.SelectedItem.Width =
      Document.Width);
    { Letters in a shape }
    Document.SetCaret(TextPlace(Document.Selected[0], 0, 0));
    Document.TypeText('도형');
    Expect('one look, begun and ended by its name', Pos('</a:solidFill></a:rPr><a:t>도형',
      Document.SelectedItem.Outer.Write) > 0);
    { In front }
    Text := Document.SelectedItem.Name;
    Document.Reorder(soFront);
    Check('in front', Text, Document[0].Items[Document[0].Items.Count - 1].Name);
    Document.Reorder(soBackward);
    Check('one back', Text, Document[0].Items[Document[0].Items.Count - 2].Name);
    Document.Reorder(soBack);
    Check('behind', Text, Document[0].Items[0].Name);
    { Copies }
    Document.DuplicateSelected(100000, 100000);
    Check('copied', '4', IntToStr(Document[0].Items.Count));
    Expect('beside it', Document.SelectedItem.X = Document[0].Items[0].X + 100000);
    Expect('its own number', Document.SelectedItem.Id <> Document[0].Items[0].Id);
    { A picture }
    Picture := BytesOfText('not really a picture');
    Expect('a picture', Document.AddPicture('PNG', Picture, 0, 0, 1000000, 1000000));
    Expect('no picture', not Document.AddPicture('exe', Picture, 0, 0, 1000000, 1000000));
    Expect('its bytes', SameBytes(Picture, Document.Media(Document.SelectedItem.Media)));
    Text := Document.CopySelected;
    Before := Document.SelectedItem.Media;
    CheckSaved('items', Document);
    Document.DeleteSelected;
    Expect('the picture is gone', not Document.Package.Has(Before));
    Expect('back from the clipboard', Document.PasteItems(Text));
    Expect('with its bytes', SameBytes(Picture, Document.Media(Document.SelectedItem.Media)));
    Expect('nothing from other text', not Document.PasteItems('<x/>'));
    Document.SetPreset('roundRect');
    Check('another outline', 'roundRect', Document.SelectedItem.Preset);
    Document.SelectAll;
    Document.DistributeSelected(False);
    CheckSaved('more items', Document);
    Document.DeleteSelected;
    Check('empty', '0', IntToStr(Document[0].Items.Count));
    while Document.CanUndo do
      Document.Undo;
    Expect('all taken back', not Document.Modified);
  finally
    Document.Free;
  end;
end;

procedure TestConnectors;
var
  Document: TSlideDocument;
  Text: string;
  Item: TSlideItem;
begin
  Document := NewDocument;
  try
    Document.PasteItems('<arti-office-slide-items>' +
      '<p:sp><p:nvSpPr><p:cNvPr id="4" name="A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
      '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>' +
      '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="5" name="B"/><p:cNvCxnSpPr><a:stCxn id="4" idx="3"/>' +
      '<a:endCxn id="77" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm>' +
      '<a:off x="1000000" y="500000"/><a:ext cx="2000000" cy="500000"/></a:xfrm>' +
      '<a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>' +
      '</arti-office-slide-items>');
    Check('both are there', '2', IntToStr(Document[0].Items.Count));
    Text := Document[0].Items[1].Outer.Write;
    Expect('holds on to the new shape', Pos('<a:stCxn id="' + Document[0].Items[0].Id + '"',
      Text) > 0);
    Expect('holds on to nothing else', Pos('endCxn', Text) = 0);
    Document.Select(Document[0].Items[0].Path);
    Document.MoveSelected(500000, 1000000);
    Item := Document[0].Items[1];
    Expect('the line follows', (Item.X = 1500000) and (Item.Width = 1500000) and
      (Item.Y = 1000000) and (Item.Height = 500000) and Item.FlipV);
    CheckSaved('connectors', Document);
  finally
    Document.Free;
  end;
end;

procedure TestTables;
var
  Document: TSlideDocument;
  Item: TSlideItem;

  function Shape: string;
  var
    R, C: Integer;
  begin
    Shape := '';
    Item := Document.SelectedItem;
    for R := 0 to High(Item.Rows) do
    begin
      Shape := Shape + '|';
      for C := 0 to High(Item.Rows[R]) do
        with Item.Rows[R][C] do
          if Merged then
            Shape := Shape + '.'
          else
            Shape := Shape + Body.Text + IntToStr(ColSpan) + IntToStr(RowSpan) + ' ';
    end;
  end;

begin
  Document := NewDocument;
  try
    Document.AddTable(2, 2, 1000000, 1000000, 4000000, 800000);
    Document.TypeText('a');
    Document.NextCell(True);
    Document.TypeText('b');
    Document.NextCell(True);
    Document.TypeText('c');
    Document.NextCell(True);
    Document.TypeText('d');
    Check('a table', '|a11 b11 |c11 d11 ', Shape);
    Document.NextCell(True);
    Check('a row behind the last', '|a11 b11 |c11 d11 |11 11 ', Shape);
    Expect('it is higher', Document.SelectedItem.Height = 1200000);
    Document.NextCell(False);
    Check('back in the last', 'd', TextAt(Document));
    Expect('a column', Document.ChangeTable(tcColumnLeft));
    Check('three columns', '|a11 11 b11 |c11 11 d11 |11 11 11 ', Shape);
    Expect('it is wider', Document.SelectedItem.Width = 6000000);
    Expect('less rows', Document.ChangeTable(tcDeleteRow));
    Document.SetCaret(TextPlace(Document.Selected[0], 0, 0, 0, 0));
    Expect('merged', Document.ChangeTable(tcMergeRight));
    Expect('merged again', Document.ChangeTable(tcMergeRight));
    Check('one wide cell', '|a'#10'b31 ..|11 11 11 ', Shape);
    Expect('no new rows now', not Document.ChangeTable(tcRowAbove));
    Expect('split', Document.ChangeTable(tcSplit));
    Check('three cells', '|a'#10'b11 11 11 |11 11 11 ', Shape);
    Expect('down', Document.ChangeTable(tcMergeDown));
    Check('one high cell', '|a'#10'b12 11 11 |.11 11 ', Shape);
    Document.Undo;
    Document.SetTableStyle(NoStyleGrid);
    Document.SetTableFlag(tfFirstRow, False);
    Document.SetTableFlag(tfLastCol, True);
    Expect('flags', Document.SelectedItem.TableFlags = [tfBandRow, tfLastCol]);
    Check('style', NoStyleGrid, Document.SelectedItem.TableStyleId);
    Document.SetFill($FF123456);
    Expect('the fill of a cell', Document.SelectedItem.Rows[0][0].Fill.Color = $FF123456);
    Expect('only of that one', Document.SelectedItem.Rows[0][1].Fill.Color <> $FF123456);
    Document.SetColumnWidth(Document.Selected[0], 1, 500000);
    Expect('a narrow column', Document.SelectedItem.Width = 4500000);
    Document.SetRowHeight(Document.Selected[0], 0, 1000000);
    Expect('a high row', Document.SelectedItem.Height = 1400000);
    Document.SetFrame(Document.Selected[0], 0, 0, 9000000, 2800000, 0, False, False);
    Expect('columns go with the frame', (Document.SelectedItem.ColumnWidths[1] = 1000000) and
      (Document.SelectedItem.RowHeights[0] = 2000000));
    CheckSaved('tables', Document);
  finally
    Document.Free;
  end;
end;

procedure TestSlides;
var
  Document: TSlideDocument;
  Layouts: TSlideLayouts;
  Info: TSlideLayoutInfo;
  Count, I: Integer;
  Name: string;
begin
  Document := NewDocument;
  try
    Layouts := Document.Layouts;
    Check('layouts', '6', IntToStr(Length(Layouts)));
    for Info in Layouts do
      if Info.Name = 'Title and Content' then
        Document.AddSlide(Info);
    Check('two slides', '2', IntToStr(Document.SlideCount));
    Check('the new one', '1', IntToStr(Document.Current));
    Check('its layout', 'Title and Content', Document.LayoutOf(1));
    Check('its places', '2', IntToStr(Document[1].Items.Count));
    Expect('from the layout', Document[1].Items[0].Width = 10515600);
    Document.SetCaret(TextPlace(Document[1].Items[0].Path, 0, 0));
    Document.TypeText('제목');
    Document.DuplicateSlide;
    Check('three slides', '3', IntToStr(Document.SlideCount));
    Check('with its text', '제목', Document[2].Items[0].Body.Text);
    Document.MoveSlide(2, 0);
    Check('moved', '제목', Document[0].Items[0].Body.Text);
    Document.SetSlideHidden(True);
    Expect('hidden', Document[0].IsHidden);
    Document.SetBackground($FF223344);
    Expect('background', Document[0].HasOwnBack and (Document[0].Back.Color = $FF223344) and
      not Document[1].HasOwnBack);
    for Info in Document.Layouts do
      if Info.Name = 'Two Content' then
        Document.SetLayout(Info);
    Check('one more place', '3', IntToStr(Document[0].Items.Count));
    Check('the text stays', '제목', Document[0].Items[0].Body.Text);
    Document.SetSlideSize(9144000, 6858000);
    Expect('smaller', (Document.Width = 9144000) and
      (Abs(Document[0].Items[1].X - 628650) < 2));
    CheckSaved('slides', Document);
    Count := Length(Document.Package.Parts);
    Document.DeleteSlide;
    Document.DeleteSlide;
    Document.DeleteSlide;
    Check('one slide stays', '1', IntToStr(Document.SlideCount));
    Expect('parts are only marked', Length(Document.Package.Parts) >= Count);
    CheckSaved('one slide', Document);
    while Document.CanUndo do
      Document.Undo;
    Expect('slides taken back', not Document.Modified);
  finally
    Document.Free;
  end;
  Document := OpenFixture('01_standard_business.pptx');
  try
    Count := Document.SlideCount;
    for I := 0 to Count - 1 do
    begin
      Document.Current := I * 2;
      Document.DuplicateSlide;
    end;
    Check('all twice', IntToStr(Count * 2), IntToStr(Document.SlideCount));
    for I := 0 to Count - 1 do
      Check('copy ' + IntToStr(I), Document[I * 2].Items[0].Body.Text,
        Document[I * 2 + 1].Items[0].Body.Text);
    Document.Current := 0;
    Name := Document[0].PartName;
    Document.DeleteSlide;
    Expect('its part is gone', not Document.Package.Has(Name));
    CheckSaved('copies', Document);
  finally
    Document.Free;
  end;
end;

procedure TestSearch;
var
  Document: TSlideDocument;
  Count: Integer;
begin
  Document := NewDocument;
  try
    Document.AddTextBox(0, 0, 3000000, 400000);
    Document.TypeText('One two ONE'#10'three one');
    Document.DuplicateSlide;
    Document.Current := 0;
    Expect('found', Document.FindText('one', True));
    Check('the first', '0:0:0', Format('%d:%d:%d', [Document.Current, Document.Anchor.Para,
      Document.Anchor.Offset]));
    Document.FindText('one', True);
    Check('the second', '0:0:8', Format('%d:%d:%d', [Document.Current, Document.Anchor.Para,
      Document.Anchor.Offset]));
    Document.FindText('one', True);
    Document.FindText('one', True);
    Check('on the next slide', '1:0:0', Format('%d:%d:%d', [Document.Current,
      Document.Anchor.Para, Document.Anchor.Offset]));
    Document.FindText('one', False);
    Check('back again', '0:1:6', Format('%d:%d:%d', [Document.Current, Document.Anchor.Para,
      Document.Anchor.Offset]));
    Expect('not there', not Document.FindText('four', True));
    Count := Document.ReplaceAll('one', '하나');
    Check('replaced', '6', IntToStr(Count));
    Check('new text', '하나 two 하나'#10'three 하나', Document[1].Items[0].Body.Text);
    Document.Undo;
    Check('old text', 'One two ONE'#10'three one', Document[1].Items[0].Body.Text);
  finally
    Document.Free;
  end;
end;

{ Many changes in a row, which are the same in every run. Whatever they do, the file can be read
  again, and all of it can be taken back. }
procedure TestMany(const Title: string; const Bytes: TBytes);
var
  Document: TSlideDocument;
  Before: string;
  Step, Kind: Integer;
  Seed: LongWord;
  Change: TRunChange;
  Paras: TParaChange;
  Texts: TSlideItem;
  Clip: string;
  Layouts: TSlideLayouts;

  function Next(Limit: Integer): Integer;
  begin
    Seed := LongWord((QWord(Seed) * 1103515245 + 12345) and $7FFFFFFF);
    Next := (Seed shr 8) mod LongWord(Max(1, Limit));
  end;

  function AnyItem: TSlideItem;
  begin
    Result := nil;
    if Document[Document.Current].Items.Count = 0 then Exit;
    Result := Document[Document.Current].Items[Next(Document[Document.Current].Items.Count)];
    if (Result.Kind = ikGroup) and (Result.Count > 0) and (Next(2) = 0) then
      Result := Result[Next(Result.Count)];
  end;

begin
  Seed := 4711;
  Clip := '';
  Document := TSlideDocument.Create(Bytes);
  Document.Metrics := Metrics;
  try
    Before := SlidesText(Document);
    for Step := 1 to 180 do
    begin
      Kind := Next(34);
      try
        case Kind of
          0..3:
            begin
              Texts := AnyItem;
              if Texts <> nil then
                if (Texts.Kind = ikTable) and (Texts.Rows <> nil) then
                  Document.SetCaret(TextPlace(Texts.Path, Next(3), Next(20),
                    Next(Length(Texts.Rows)), 0))
                else
                  Document.SetCaret(TextPlace(Texts.Path, Next(3), Next(20)));
              if Next(2) = 0 then
                MoveTo(Document, Next(3), Next(30) * 3, True);
            end;
          4..6: Document.TypeText('글자 ' + IntToStr(Step));
          7: Document.TypeText(#10);
          8: Document.TypeText('x'#11'y');
          9: Document.Erase(Next(2) = 0, Next(2) = 0);
          10:
            begin
              Change := NoRunChange;
              Change.Switches[TRunSwitch(Next(4))] := TTriState(1 + Next(2));
              Change.Step := Next(5) - 2;
              Document.FormatText(Change);
            end;
          11:
            begin
              Paras := NoParaChange;
              Paras.Bullet := TBulletKind(Next(4));
              Paras.BulletText := '-';
              Paras.Scheme := 'arabicPeriod';
              Paras.LevelStep := Next(3) - 1;
              Document.FormatParagraphs(Paras);
            end;
          12: Document.AddShape('star5', Next(5000000), Next(5000000), 1000000, 900000);
          13: Document.AddTextBox(Next(5000000), Next(5000000), 2000000, 400000);
          14: Document.AddTable(1 + Next(3), 1 + Next(4), 100000, 100000, 3000000, 900000);
          15..16:
            begin
              Texts := AnyItem;
              if Texts <> nil then
                Document.Select(Texts.Path, Next(2) = 0);
            end;
          17: Document.MoveSelected(Next(200000), -Next(100000));
          18: Document.Group;
          19: Document.Ungroup;
          20: Document.DeleteSelected;
          21: Document.DuplicateSelected(100000, 100000);
          22: Document.Reorder(TShapeOrder(Next(4)));
          23: Document.SetFill($FF000000 or LongWord(Next($FFFFFF)));
          24: Document.SetStroke($FF000000 or LongWord(Next($FFFFFF)), 12700);
          25: Document.ChangeTable(TTableChange(Next(9)));
          26:
            begin
              Layouts := Document.Layouts;
              Document.AddSlide(Layouts[Next(Length(Layouts))]);
            end;
          27: Document.DuplicateSlide;
          28: Document.DeleteSlide;
          29: Document.Current := Next(Document.SlideCount);
          30: Clip := Document.CopySelected;
          31: Document.PasteItems(Clip);
          32: Document.Undo;
          33: Document.AlignSelected(TAlignItems(Next(6)));
        end;
        if Step mod 30 = 0 then
          CheckSaved(Title + '-' + IntToStr(Step), Document);
      except
        on E: Exception do
        begin
          DumpExceptionBackTrace(Output);
          Fail(Title + ' step ' + IntToStr(Step) + ' kind ' + IntToStr(Kind), '', E.ClassName +
            ' ' + E.Message);
          raise;
        end;
      end;
    end;
    while Document.CanUndo do
      Document.Undo;
    Check(Title + ' taken back', Before, SlidesText(Document));
    Expect(Title + ' bytes', SameBytes(Bytes, Document.Save));
  finally
    Document.Free;
  end;
end;

procedure TestRefused;
var
  Got: string;
begin
  Got := '';
  try
    TSlideDocument.Create(ReadBytes(Root +
      '/packages/docx2hwp/tests/fixtures/notice.docx')).Free;
  except
    on E: Exception do
      Got := 'refused';
  end;
  Check('a document of Word', 'refused', Got);
end;

begin
  Plain := DefaultFormatSettings;
  Plain.DecimalSeparator := '.';
  Plain.ThousandSeparator := #0;
  Root := ExtractFileDir(ExpandFileName(ParamStr(1))) + '/files';
  OutFolder := ParamStr(2);
  Metrics := TRoughMetrics.Create;
  RunGolden(ParamStr(1));
  TestTyping;
  TestItems;
  TestConnectors;
  TestTables;
  TestSlides;
  TestSearch;
  TestMany('business', ReadBytes(Root +
    '/packages/pptx-engine/tests/fixtures/01_standard_business.pptx'));
  TestMany('unicode', ReadBytes(Root +
    '/packages/pptx-engine/tests/fixtures/05_unicode_cjk_emoji.pptx'));
  TestMany('notes', ReadBytes(Root +
    '/packages/pptx-engine/tests/fixtures/notes/01-formatted-notes.pptx'));
  TestMany('groups', GroupsDeck);
  TestRefused;
  Metrics.Free;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
