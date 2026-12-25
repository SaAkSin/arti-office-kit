{ Compares where the cells of a page are, and what is painted for them, with draw.io itself: see
  golden-drawing.mjs. Run with run.sh. }
program DrawingTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Math, Office.Json, Office.Numbers, Office.Drawio.Style, Office.Drawio.Document,
  Office.Drawio.Layout, Office.Drawio.Shapes;

var
  Checks, Failures, Shown: Integer;

procedure Fail(const What, Wanted, Got: string);
begin
  Inc(Failures);
  Inc(Shown);
  if Shown > 15 then Exit;
  WriteLn('FAILED ', What);
  WriteLn('  wanted ', Copy(Wanted, 1, 400));
  WriteLn('  got    ', Copy(Got, 1, 400));
end;

function NumbersText(const Values: array of Double): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to High(Values) do
    Result := Result + SysUtils.Format('%.2f ', [Values[I]]);
end;

procedure CheckNumbers(const What: string; Wanted: TJson; const Got: array of Double);
var
  I: Integer;
  Same: Boolean;
  Text: string;
begin
  Inc(Checks);
  Text := '';
  Same := Wanted.Count = Length(Got);
  for I := 0 to Wanted.Count - 1 do
  begin
    Text := Text + SysUtils.Format('%.2f ', [Wanted[I].AsNumber]);
    if Same and (Abs(Wanted[I].AsNumber - Got[I]) > 0.02) then
      Same := False;
  end;
  if not Same then
    Fail(What, Text, NumbersText(Got));
end;

{ The numbers between the letters of a path, and the letters }
function PathOf(const Text: string; out Values: TJson): string;
var
  At, From: Integer;
  Value: Double;
begin
  Result := '';
  Values := TJson.CreateArray;
  At := 1;
  while At <= Length(Text) do
  begin
    if Text[At] in ['A'..'Z'] then
      Result := Result + Text[At];
    if Text[At] in ['0'..'9', '-', '.'] then
    begin
      From := At;
      while (At <= Length(Text)) and (Text[At] in ['0'..'9', '-', '.', 'e']) do
        Inc(At);
      ReadNumber(Copy(Text, From, At - From), Value);
      Values.Add(TJson.CreateNumber(Value));
    end
    else
      Inc(At);
  end;
end;

procedure CheckMark(const What: string; Wanted: TJson; Mark: TDiagramMark);
const
  Letters: array[TPathStepKind] of string = ('M', 'L', 'C', 'Z');
var
  Values: TJson;
  Got: array of Double;
  Steps, Text, Dash: string;
  I: Integer;
  Alpha: Double;

  procedure Add(X, Y: Double);
  begin
    SetLength(Got, Length(Got) + 2);
    Got[High(Got) - 1] := X;
    Got[High(Got)] := Y;
  end;

begin
  Steps := '';
  for I := 0 to High(Mark.Steps) do
  begin
    { A side that only leads back to the start }
    if (I = High(Mark.Steps) - 1) and (Mark.Steps[I].Kind = skLine) and
      (Mark.Steps[I + 1].Kind = skClose) and (Abs(Mark.Steps[I].X - Mark.Steps[0].X) < 0.001) and
      (Abs(Mark.Steps[I].Y - Mark.Steps[0].Y) < 0.001) then
      Continue;
    Steps := Steps + Letters[Mark.Steps[I].Kind];
    if Mark.Steps[I].Kind = skCurve then
    begin
      Add(Mark.Steps[I].X1, Mark.Steps[I].Y1);
      Add(Mark.Steps[I].X2, Mark.Steps[I].Y2);
    end;
    if Mark.Steps[I].Kind <> skClose then
      Add(Mark.Steps[I].X, Mark.Steps[I].Y);
  end;
  Text := PathOf(TextOf(Wanted.Find('d')), Values);
  try
    Inc(Checks);
    if Text <> Steps then
      Fail(What + ' steps', Text + ' ' + TextOf(Wanted.Find('d')), Steps + ' ' + NumbersText(Got))
    else
      CheckNumbers(What + ' ' + Text, Values, Got);
  finally
    Values.Free;
  end;
  Alpha := Mark.FillAlpha;
  if Mark.Fill = '' then
    Alpha := Mark.StrokeAlpha;
  Dash := '';
  for I := 0 to High(Mark.Dash) do
    Dash := Trim(Dash + ' ' + DoubleToJsonText(Mark.Dash[I] / Mark.StrokeWidth));
  Steps := LowerCase(SysUtils.Format('%s|%s|%.2f|%.2f|%s', [Mark.Fill, Mark.Stroke,
    Mark.StrokeWidth, Alpha, Dash]));
  Alpha := 1;
  if Wanted.Find('alpha') <> nil then
    Alpha := Wanted.Find('alpha').AsNumber;
  Text := '0.00';
  if Wanted.Find('width') <> nil then
    Text := SysUtils.Format('%.2f', [Wanted.Find('width').AsNumber]);
  Text := LowerCase(SysUtils.Format('%s|%s|%s|%.2f|%s', [PlainColour(TextOf(Wanted.Find('fill')),
    ''), PlainColour(TextOf(Wanted.Find('stroke')), ''), Text, Alpha, TextOf(Wanted.Find('dash'))]));
  Inc(Checks);
  if Text <> Steps then
    Fail(What + ' look', Text, Steps);
end;

procedure CheckPage(Number: Integer; const Line: string);
var
  Test, Cells, Wanted: TJson;
  Document: TDiagramDocument;
  Layout: TDiagramLayout;
  Place: TCellPlace;
  Painter: TShapePainter;
  I, J: Integer;
  What, Xml: string;
  Points: array of Double;
begin
  Test := TJson.Parse(Line);
  Document := nil;
  Layout := nil;
  Painter := TShapePainter.Create;
  try
    Xml := TextOf(Test.Find('xml'));
    Document := TDiagramDocument.CreateFrom('a.drawio', BytesOf(RawByteString(Xml)));
    Layout := TDiagramLayout.Create(Document.Page);
    Cells := Test.Find('cells');
    for I := 0 to Cells.Count - 1 do
    begin
      Wanted := Cells[I];
      What := SysUtils.Format('page %d %s "%s"', [Number, Cells.Keys[I],
        Document.Page.Find(Cells.Keys[I]).Style]);
      Place := Layout.Find(Cells.Keys[I]);
      Inc(Checks);
      if Place = nil then
      begin
        Fail(What, 'shown', 'not shown');
        Continue;
      end;
      CheckNumbers(What + ' box', Wanted.Find('box'), [Place.Box.X, Place.Box.Y, Place.Box.Width,
        Place.Box.Height]);
      if Wanted.Find('points') <> nil then
      begin
        SetLength(Points, Length(Place.Points) * 2);
        for J := 0 to High(Place.Points) do
        begin
          Points[J * 2] := Place.Points[J].X;
          Points[J * 2 + 1] := Place.Points[J].Y;
        end;
        CheckNumbers(What + ' points', Wanted.Find('points'), Points);
      end;
      CheckNumbers(What + ' label', Wanted.Find('label'), [Place.LabelX, Place.LabelY]);
      Painter.Clear;
      Painter.Paint(Place);
      Inc(Checks);
      if Painter.Count <> Wanted.Find('marks').Count then
        Fail(What + ' marks', IntToStr(Wanted.Find('marks').Count) + ' ' +
          Wanted.Find('marks').ToText, IntToStr(Painter.Count))
      else
        for J := 0 to Painter.Count - 1 do
          CheckMark(What + SysUtils.Format(' mark %d', [J]), Wanted.Find('marks')[J], Painter[J]);
    end;
    Inc(Checks);
    if Layout.Count <> Cells.Count then
      Fail(SysUtils.Format('page %d', [Number]), IntToStr(Cells.Count) + ' cells',
        IntToStr(Layout.Count) + ' cells');
  finally
    Painter.Free;
    Layout.Free;
    Document.Free;
    Test.Free;
  end;
end;

var
  Lines: TStringList;
  I: Integer;
begin
  SetExceptionMask([exInvalidOp, exDenormalized, exZeroDivide, exOverflow, exUnderflow,
    exPrecision]);
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(ParamStr(1));
    for I := 0 to Lines.Count - 1 do
      try
        CheckPage(I + 1, Lines[I]);
      except
        on E: Exception do
          Fail(SysUtils.Format('page %d', [I + 1]), 'no error', E.Message);
      end;
  finally
    Lines.Free;
  end;
  WriteLn(SysUtils.Format('DrawingTests: %d checks, %d failed', [Checks, Failures]));
  if Failures > 0 then
    Halt(1);
end.
