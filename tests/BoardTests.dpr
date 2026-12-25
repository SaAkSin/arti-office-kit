{ Compares what this program makes of edits, templates and Excalidraw drawings, and the paths that it
  draws, with packages/whiteboard-engine and apps/whiteboard. The results of those are in
  golden-board.jsonl. After that come the parts that only this program has.

    BoardTests golden-board.jsonl }
program BoardTests;

{$mode delphi}{$H+}

uses
  {$ifdef unix}cwstring,{$endif}
  Classes, SysUtils, Math, Office.Json, Office.Drawio.Xml, Office.Slide.Shapes, Office.Slide.Text,
  Office.Slide.Canvas, Office.Board.Model, Office.Board.Archive, Office.Board.Edit,
  Office.Board.Excalidraw, Office.Board.Shapes, Office.Board.Templates, Office.Board.Paint;

var
  Checks, Failures: Integer;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  if Failures < 60 then
    WriteLn('FAILED ', What);
end;

procedure Same(const Found, Wanted, What: string);
begin
  Check(Found = Wanted, What + #10'  found  ' + Found + #10'  wanted ' + Wanted);
end;

{ The first place where two values differ, or nothing. Fields may be in another order. }
function Difference(Found, Wanted: TJson; const Path: string): string;
var
  I: Integer;
  Other: TJson;
begin
  Result := '';
  if (Found = nil) or (Wanted = nil) then
  begin
    if Found <> Wanted then
      Result := Path + ' is missing';
    Exit;
  end;
  if (Found.Kind <> Wanted.Kind) or (Found.Kind = jkNumber) and
    (Abs(Found.AsNumber - Wanted.AsNumber) > 0.02) or (Found.Kind = jkString) and
    (Found.AsString <> Wanted.AsString) or (Found.Kind = jkBoolean) and
    (Found.AsBoolean <> Wanted.AsBoolean) or (Found.Count <> Wanted.Count) then
    Exit(Path + ': ' + Copy(Found.ToText, 1, 300) + ' instead of ' + Copy(Wanted.ToText, 1, 300));
  for I := 0 to Wanted.Count - 1 do
  begin
    if Wanted.Kind = jkObject then
    begin
      Other := Found.Find(Wanted.Keys[I]);
      Result := Difference(Other, Wanted[I], Path + '.' + Wanted.Keys[I]);
    end
    else
      Result := Difference(Found[I], Wanted[I], Path + '[' + IntToStr(I) + ']');
    if Result <> '' then
      Exit;
  end;
end;

procedure SameValue(Found, Wanted: TJson; const What: string);
var
  Text: string;
begin
  Text := Difference(Found, Wanted, '');
  Check(Text = '', What + ' ' + Text);
end;

function FromBase64(const Text: string): TBytes;
begin
  DecodeBase64(Text, Result);
end;

{ How far the points of one path are from the lines of the other }
function Apart(const A, B: TSlidePath): Double;
var
  First, Second: TDoublesList;
  I, J, K, L: Integer;
  X, Y, DX, DY, T, Best: Double;
begin
  Result := 0;
  First := A.Flatten;
  Second := B.Flatten;
  if (First = nil) <> (Second = nil) then
    Exit(1e9);
  for I := 0 to High(First) do
    for J := 0 to Length(First[I]) div 2 - 1 do
    begin
      X := First[I][J * 2];
      Y := First[I][J * 2 + 1];
      Best := 1e9;
      for K := 0 to High(Second) do
        for L := 0 to Length(Second[K]) div 2 - 2 do
        begin
          DX := Second[K][L * 2 + 2] - Second[K][L * 2];
          DY := Second[K][L * 2 + 3] - Second[K][L * 2 + 1];
          T := 0;
          if DX * DX + DY * DY > 0 then
            T := EnsureRange(((X - Second[K][L * 2]) * DX + (Y - Second[K][L * 2 + 1]) * DY) /
              (DX * DX + DY * DY), 0, 1);
          Best := Min(Best, Hypot(X - Second[K][L * 2] - T * DX,
            Y - Second[K][L * 2 + 1] - T * DY));
        end;
      Result := Max(Result, Best);
    end;
end;

procedure SamePath(const Found: TSlidePath; const Wanted, What: string);
var
  Path: TSlidePath;
  Far: Double;
begin
  Path := SvgToPath(Wanted);
  Far := Max(Apart(Found, Path), Apart(Path, Found));
  Check(Far < 0.25, What + ' is ' + FloatToStrF(Far, ffFixed, 8, 2) + ' off');
end;

function ModeOf(const Name: string): TBatchMode;
begin
  Result := bmAllOrNothing;
  if Name = 'best_effort' then
    Result := bmBestEffort
  else if Name = 'stop_on_error' then
    Result := bmStopOnError;
end;

procedure CheckPlan(Line: TJson; Number: Integer);
var
  Plan: TBoardPlan;
  Wanted, Step, Bounds: TJson;
  I: Integer;
  Which: string;
  Area: TBoardRect;
begin
  Which := 'plan ' + IntToStr(Number);
  Wanted := Line.Find('plan');
  Plan := PlanBoardEdit(Line.Find('doc'), Line.Find('steps'), 'page-1',
    ModeOf(TextIn(Line, 'mode')));
  try
    Check(Plan.Ok = FlagIn(Wanted, 'ok'), Which + ' ok');
    Check(Plan.Changed = FlagIn(Wanted, 'changed'), Which + ' changed');
    Check(Length(Plan.Steps) = Wanted.Find('results').Count, Which + ' steps');
    for I := 0 to Min(High(Plan.Steps), Wanted.Find('results').Count - 1) do
    begin
      Step := Wanted.Find('results')[I];
      Same(Plan.Steps[I].Op + '|' + Plan.Steps[I].Created + '|' + Plan.Steps[I].Target + '|' +
        Plan.Steps[I].Code, TextIn(Step, 'op') + '|' + TextIn(Step, 'created') + '|' +
        TextIn(Step, 'target') + '|' + TextIn(Step, 'code'), Which + ' ' +
        Line.Find('steps')[I].ToText);
    end;
    SameValue(Plan.Doc, Wanted.Find('doc'), Which);
    Bounds := Line.Find('bounds');
    for I := 0 to Min(Bounds.Count, BoardPages(Plan.Doc).Count) - 1 do
    begin
      Area := PageBounds(Plan.Doc, TextIn(BoardPages(Plan.Doc)[I], 'id'));
      Check((Abs(Area.X - NumberOf(Bounds[I], 'x')) < 0.02) and
        (Abs(Area.Y - NumberOf(Bounds[I], 'y')) < 0.02) and
        (Abs(Area.W - NumberOf(Bounds[I], 'width')) < 0.02) and
        (Abs(Area.H - NumberOf(Bounds[I], 'height')) < 0.02), Which + ' bounds ' +
        Bounds[I].ToText);
    end;
  finally
    Plan.Doc.Free;
  end;
end;

procedure CheckTemplate(Line: TJson);
var
  Found, Answer, Own: TJson;
  Page, Code, Which: string;
begin
  Answer := Line.Find('answer');
  Which := 'template ' + TextIn(Line, 'builtin') + ' ' + Copy(Line.Find('template').ToText, 1, 160);
  if Line.Find('builtin') <> nil then
  begin
    Own := BuiltinTemplate(TextIn(Line, 'builtin'), TextIn(Line, 'target') = 'new_pages');
    try
      SameValue(Own, Line.Find('template'), 'built in ' + TextIn(Line, 'builtin'));
    finally
      Own.Free;
    end;
  end;
  Found := nil;
  Code := '';
  try
    try
      Found := BoardWithTemplate(Line.Find('doc'), Line.Find('template'), 'page-1', Page);
    except
      on E: EBoardError do Code := E.Code;
    end;
    if FlagIn(Answer, 'ok') then
    begin
      Same(Code, '', Which);
      if Found <> nil then
        SameValue(Found, Answer.Find('result').Find('doc'), Which);
    end
    else
      Same(Code, TextIn(Answer.Find('error'), 'code'), Which);
  finally
    Found.Free;
  end;
end;

procedure CheckExcalidraw(Line: TJson);
var
  Archive: TBoardArchive;
  Skipped: Integer;
  Code: string;
begin
  Archive := nil;
  Code := '';
  try
    try
      Archive := ImportExcalidraw(BytesOf(TextIn(Line, 'excalidraw')), TextIn(Line, 'name'), 'b1',
        'p1', '그림', Skipped);
    except
      on E: EBoardError do Code := E.Code;
    end;
    Same(Code, TextIn(Line, 'code'), TextIn(Line, 'name'));
    if (Archive <> nil) and (Line.Find('doc') <> nil) then
    begin
      SameValue(Archive.Doc, Line.Find('doc'), TextIn(Line, 'name'));
      Check(Skipped = Round(NumberOf(Line, 'skipped')), 'skipped');
    end;
  finally
    Archive.Free;
  end;
end;

function SameBytes(const A, B: TBytes): Boolean;
begin
  Result := (Length(A) = Length(B)) and ((A = nil) or CompareMem(@A[0], @B[0], Length(A)));
end;

procedure CheckArchive(Line: TJson);
var
  Archive, Again: TBoardArchive;
  Data, Saved: TBytes;
  Code: string;
  Header: TImageHeader;
  Doc: TJson;
begin
  Data := FromBase64(TextIn(Line, 'archive'));
  Archive := nil;
  Code := '';
  try
    try
      Archive := TBoardArchive.Open(Data);
    except
      on E: EBoardError do Code := E.Code;
    end;
    Same(Code, TextIn(Line, 'code'), 'archive of ' + IntToStr(Length(Data)));
    if Archive = nil then
      Exit;
    SameValue(Archive.Doc, Line.Find('doc'), 'archive');
    Check(not Archive.IsChanged, 'nothing is changed');
    Check(SameBytes(Archive.Save(Now), Data), 'the same bytes');
    Check(ReadImageHeader(Archive.Resource('pic'), Header) and (Header.Width = 2) and
      (Header.Height = 3), 'the picture');
    Doc := Archive.Doc.Clone;
    BoardPages(Doc)[0].Put('title', '다른 이름');
    Archive.SetDocument(Doc);
    Check(Archive.IsChanged, 'changed');
    Saved := Archive.Save(Now);
    Again := TBoardArchive.Open(Saved);
    try
      Same(TextIn(BoardPages(Again.Doc)[0], 'title'), '다른 이름', 'the title that was changed');
      Check(SameBytes(Again.Resource('pic'), Archive.Resource('pic')), 'the picture stays');
    finally
      Again.Free;
    end;
  finally
    Archive.Free;
  end;
end;

function PointIn(Value: TJson; const Key: string): TBoardPoint;
begin
  Result := BoardPoint(NumberOf(Member(Value, Key), 'x'), NumberOf(Member(Value, Key), 'y'));
end;

procedure CheckConnector(Line: TJson; Number: Integer);
var
  Args, Wanted: TJson;
  First, Last: TConnectorEnd;
  Look: TConnectorLook;
  Ways: TBoardPoints;
  I: Integer;
  Which: string;

  procedure CheckHead(const Head: TConnectorHead; Shape: TJson);
  begin
    if (Shape = nil) or (Shape.Kind = jkNull) then
      Check(Head.Kind = hkNone, Which + ' has no head')
    else if TextIn(Shape, 'kind') = 'circle' then
      Check((Head.Kind = hkRing) and (Abs(Head.Radius - NumberOf(Shape, 'radius')) < 0.01),
        Which + ' has a ring')
    else
      SamePath(Head.Path, TextIn(Shape, 'path'), Which + ' head');
  end;

begin
  Args := Line.Find('connector');
  Wanted := Line.Find('look');
  Which := 'connector ' + IntToStr(Number) + ' ' + Args.ToText;
  First := Default(TConnectorEnd);
  Last := First;
  First.Point := PointIn(Args, 'start');
  Last.Point := PointIn(Args, 'end');
  First.HasNormal := IsRecord(Args.Find('out'));
  First.Normal := PointIn(Args, 'out');
  Last.HasNormal := IsRecord(Args.Find('back'));
  Last.Normal := PointIn(Args, 'back');
  SetLength(Ways, Args.Find('ways').Count);
  for I := 0 to High(Ways) do
    Ways[I] := BoardPoint(NumberOf(Args.Find('ways')[I], 'x'), NumberOf(Args.Find('ways')[I],
      'y'));
  Look := ConnectorLook(First, Last, Ways, NumberOf(Args, 'width'), TextIn(Args, 'first'),
    TextIn(Args, 'last'), TextIn(Args, 'routing'));
  SamePath(Look.Shaft, TextIn(Wanted, 'shaftPath'), Which + ' shaft');
  SamePath(Look.Full, TextIn(Wanted, 'fullPath'), Which + ' path');
  CheckHead(Look.StartHead, Wanted.Find('startHead'));
  CheckHead(Look.EndHead, Wanted.Find('endHead'));
  Check(Hypot(Look.Middle.X - PointIn(Wanted, 'midpoint').X,
    Look.Middle.Y - PointIn(Wanted, 'midpoint').Y) < 0.05, Which + ' middle');
end;

procedure CheckStroke(Line: TJson);
var
  Points: TStrokePoints;
  I: Integer;
  List: TJson;
begin
  List := Line.Find('points');
  SetLength(Points, List.Count);
  for I := 0 to High(Points) do
  begin
    Points[I].X := List[I][0].AsNumber;
    Points[I].Y := List[I][1].AsNumber;
    Points[I].Pressure := List[I][2].AsNumber;
  end;
  SamePath(StrokeOutline(Points, NumberOf(Line, 'width'), TextIn(Line, 'tool') = 'highlighter'),
    TextIn(Line, 'outline'), 'stroke of ' + IntToStr(List.Count));
end;

{ Without the attributes that make no difference }
function PlainSvg(const Svg: string): string;
begin
  Result := StringReplace(Svg, ' stroke-linejoin="round" stroke-linecap="round"',
    ' stroke-linecap="round"', [rfReplaceAll]);
  Result := StringReplace(Result, ' stroke-linecap="round" stroke-linejoin="round"',
    ' stroke-linecap="round"', [rfReplaceAll]);
  Result := StringReplace(Result, ' rx="0"', '', [rfReplaceAll]);
  Result := StringReplace(Result, ' fill="none"', '', [rfReplaceAll]);
  Result := StringReplace(Result, '.00 ', ' ', [rfReplaceAll]);
  Result := StringReplace(Result, '0 ', ' ', [rfReplaceAll]);
end;

procedure CheckLine(Line: TJson; Number: Integer);
var
  Code: string;
  Area: TBoardRect;
  Size: TBoardPoint;
begin
  if Line.Find('order') <> nil then
    Same(OrderBetween(TextIn(Line, 'before'), TextIn(Line, 'after')), TextIn(Line, 'order'),
      'between ' + TextIn(Line, 'before') + ' and ' + TextIn(Line, 'after'))
  else if Line.Find('steps') <> nil then
    CheckPlan(Line, Number)
  else if Line.Find('template') <> nil then
    CheckTemplate(Line)
  else if Line.Find('excalidraw') <> nil then
    CheckExcalidraw(Line)
  else if Line.Find('archive') <> nil then
    CheckArchive(Line)
  else if Line.Find('validate') <> nil then
  begin
    Code := '';
    try
      ValidateBoard(Line.Find('validate'));
    except
      on E: EBoardError do Code := E.Code;
    end;
    Same(Code, TextIn(Line, 'code'), 'valid ' + Copy(Line.Find('validate').ToText, 1, 400));
  end
  else if Line.Find('shape') <> nil then
  begin
    SamePath(ShapeOutline(TextIn(Line, 'shape'), NumberOf(Line, 'w'), NumberOf(Line, 'h'), 1),
      TextIn(Line, 'path'), TextIn(Line, 'shape'));
    Area := ShapeTextArea(TextIn(Line, 'shape'), NumberOf(Line, 'w'), NumberOf(Line, 'h'));
    Check((Abs(Area.X - NumberOf(Line.Find('area'), 'left')) < 0.01) and
      (Abs(Area.Y - NumberOf(Line.Find('area'), 'top')) < 0.01) and
      (Abs(Area.W - NumberOf(Line.Find('area'), 'width')) < 0.01) and
      (Abs(Area.H - NumberOf(Line.Find('area'), 'height')) < 0.01), 'words of ' +
      TextIn(Line, 'shape') + Line.Find('area').ToText);
  end
  else if Line.Find('lift') <> nil then
    SamePath(LiftShadow(BoardRect(10, 20, 208, 204)), TextIn(Line, 'lift'), 'lift')
  else if Line.Find('connector') <> nil then
    CheckConnector(Line, Number)
  else if Line.Find('points') <> nil then
    CheckStroke(Line)
  else if Line.Find('sticker') <> nil then
  begin
    Same(PlainSvg(StickerSvg(TextIn(Line, 'sticker'), '')), PlainSvg(TextIn(Line, 'svg')),
      TextIn(Line, 'sticker'));
    Same(PlainSvg(StickerSvg(TextIn(Line, 'sticker'), '#2563EB')), PlainSvg(TextIn(Line, 'tinted')),
      'with a color');
  end
  else if Line.Find('measure') <> nil then
  begin
    Size := TextBoxSize(TextIn(Line, 'measure'), NumberOf(Line, 'size'), FlagIn(Line, 'boxed'));
    Check((Size.X = NumberOf(Line.Find('box'), 'width')) and
      (Size.Y = NumberOf(Line.Find('box'), 'height')), Format('box of %s: %g %g, %s',
      [TextIn(Line, 'measure'), Size.X, Size.Y, Line.Find('box').ToText]));
  end;
end;

procedure CheckGolden(const FileName: string);
var
  Lines: TStringList;
  I: Integer;
  Line: TJson;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(FileName);
    for I := 0 to Lines.Count - 1 do
    begin
      Line := TJson.Parse(Lines[I]);
      try
        CheckLine(Line, I + 1);
      except
        on E: Exception do
          Check(False, 'line ' + IntToStr(I + 1) + ' ' + E.ClassName + ' ' + E.Message);
      end;
      Line.Free;
    end;
  finally
    Lines.Free;
  end;
end;

{ Drawing }

procedure CheckPaint;
var
  Metrics: TRoughMetrics;
  Painter: TBoardPainter;
  Doc, Template: TJson;
  I: Integer;
  Page, Svg: string;
  Words: TBoardWords;
  Narrow, Wide: Double;
  Pool: TXmlPool;
begin
  Metrics := TRoughMetrics.Create;
  Painter := TBoardPainter.Create(Metrics, nil);
  try
    for I := 0 to High(BoardTemplates) do
    begin
      Doc := NewBoard('b', 'page-1', '');
      Template := BuiltinTemplate(BoardTemplates[I].Id, True);
      try
        Page := '';
        FreeAndNil(Doc);
        Doc := NewBoard('b', 'page-1', '');
        Doc := BoardWithTemplate(Doc, Template, 'page-1', Page);
        Svg := Painter.SvgOf(Doc, Page);
        Pool := TXmlPool.Create;
        try
          Check(Pool.Parse(Svg) <> nil, 'the SVG of ' + BoardTemplates[I].Id + ' can be read');
        finally
          Pool.Free;
        end;
        Check((Pos('<path', Svg) > 0) and (Pos('<text', Svg) > 0), 'something is drawn');
      finally
        Template.Free;
        Doc.Free;
      end;
    end;
    Words := Default(TBoardWords);
    Words.Rich := PlainToRich('여러 낱말로 된 글은 자리가 좁으면 여러 줄이 됩니다');
    Words.Size := 16;
    Words.Area := BoardRect(0, 0, 900, 100);
    Wide := Painter.HeightOfWords(Words);
    Words.Area.W := 120;
    Narrow := Painter.HeightOfWords(Words);
    Check((Abs(Wide - 16 * 1.46) < 0.01) and (Narrow >= 3 * Wide), 'lines of words');
    Words.Area.W := 20;
    Check(Painter.HeightOfWords(Words) > Narrow, 'a word that has no room is broken');
    Words.Rich.Free;
  finally
    Painter.Free;
    Metrics.Free;
  end;
end;

begin
  CheckGolden(ParamStr(1));
  CheckPaint;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
