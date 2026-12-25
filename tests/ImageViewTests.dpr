{ Tests of the page of the image editor, without a screen: the arithmetic against the original, the
  mouse, the keys, notes, faces, files, and many photos at once. Build with VCL_HEADLESS defined;
  see run.sh. }
program ImageViewTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Types, Math, System.UITypes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Clipbrd, Office.Json, Office.Board.Model, Office.Image.Bitmap,
  Office.Image.Codec, Office.Image.Document, Office.Image.Session, Office.Image.Faces,
  Office.Image.Notes, Office.Image.Photos, Office.ImageView;

type
  TWatcher = class
    Steps: Integer;
    Said: string;
    procedure Step(Sender: TObject; Direction: Integer);
    procedure Problem(const Text: string);
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  View: TImageView;
  Watcher: TWatcher;
  Folder: string;

procedure TWatcher.Step(Sender: TObject; Direction: Integer);
begin
  Inc(Steps, Direction);
end;

procedure TWatcher.Problem(const Text: string);
begin
  Said := Text;
end;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
end;

procedure CheckText(const Expected, Actual, What: string);
begin
  Check(Expected = Actual, Format('%s: expected "%s", got "%s"', [What, Expected, Actual]));
end;

{ Against the original }

function Near(A, B: Double): Boolean;
begin
  Result := Abs(A - B) <= 1e-7 * Max(1.0, Abs(B));
end;

function SameBox(Box: TJson; X, Y, W, H: Double): Boolean;
begin
  Result := Near(X, NumberOf(Box, 'x')) and Near(Y, NumberOf(Box, 'y')) and
    Near(W, NumberOf(Box, 'width')) and Near(H, NumberOf(Box, 'height'));
end;

function SameRect(Box: TJson; const Area: TImageRect): Boolean;
begin
  Result := SameBox(Box, Area.X, Area.Y, Area.Width, Area.Height);
end;

function RectOf(Box: TJson): TImageRect;
begin
  Result := ImageRect(Round(NumberOf(Box, 'x')), Round(NumberOf(Box, 'y')),
    Round(NumberOf(Box, 'width')), Round(NumberOf(Box, 'height')));
end;

function PointOf(P: TJson): TFloatPoint;
begin
  Result := FloatPoint(NumberOf(P, 'x'), NumberOf(P, 'y'));
end;

function IsNothing(Value: TJson): Boolean;
begin
  Result := (Value = nil) or (Value.Kind = jkNull);
end;

function SameLine(Line: TJson): Boolean;
var
  Kind: string;
  Width, Height, W, H, I: Integer;
  Ratio: Double;
  Box: TImageCropBox;
  Area: TImageRect;
  Points: TFloatPoints;
  Faces: TImageFaces;
  Marks: TFaceMarks;
  Item: TJson;
  Style: TNoteStyle;
  Widths, Heights: array of Integer;
  Plan: TStitchPlan;
  Places: TStitchPlaces;
  Job: TPhotoJob;

  function SameStyle(Other: TJson): Boolean;
  begin
    Result := (Style.Color = TextIn(Other, 'color')) and (Style.Size = NumberOf(Other, 'size')) and
      (Style.Width = NumberOf(Other, 'width')) and (Style.Plate = '') and Style.Bold;
  end;

begin
  Kind := TextIn(Line, 'kind');
  Width := Round(NumberOf(Line.Find('picture'), 'width'));
  Height := Round(NumberOf(Line.Find('picture'), 'height'));
  Result := True;
  if Kind = 'crop' then
  begin
    Ratio := 0;
    if not IsNothing(Line.Find('ratio')) then
      Ratio := NumberOf(Line, 'ratio');
    Area := RectOf(Line.Find('start'));
    Box := FitCropRatio(CropBoxOf(Area.X, Area.Y, Area.Width, Area.Height), Ratio);
    Box := DraggedCrop(Box, TextIn(Line, 'handle'), NumberOf(Line, 'dx'), NumberOf(Line, 'dy'),
      Width, Height, Ratio);
    Result := SameBox(Line.Find('box'), Box.X, Box.Y, Box.Width, Box.Height) and
      SameRect(Line.Find('whole'), WholeCrop(Box, Width, Height));
  end
  else if Kind = 'between' then
  begin
    Result := BoxBetween(PointOf(Line.Find('a')), PointOf(Line.Find('b')), Width, Height, Area) =
      not IsNothing(Line.Find('box'));
    if Result and not IsNothing(Line.Find('box')) then
      Result := SameRect(Line.Find('box'), Area);
  end
  else if Kind = 'smooth' then
  begin
    SetLength(Points, Line.Find('points').Count);
    for I := 0 to High(Points) do
      Points[I] := PointOf(Line.Find('points')[I]);
    Points := SmoothLine(Points, NumberOf(Line, 'step'));
    Result := Length(Points) = Line.Find('line').Count;
    if Result then
      for I := 0 to High(Points) do
        Result := Result and Near(Points[I].X, NumberOf(Line.Find('line')[I], 'x')) and
          Near(Points[I].Y, NumberOf(Line.Find('line')[I], 'y'));
    Item := PathJson(Points, 7);
    try
      Result := Result and (Item.ToText = Line.Find('path').ToText);
    finally
      Item.Free;
    end;
  end
  else if Kind = 'faces' then
  begin
    SetLength(Faces, Line.Find('faces').Count);
    for I := 0 to High(Faces) do
    begin
      Item := Line.Find('faces')[I];
      Faces[I].X := NumberOf(Item, 'x');
      Faces[I].Y := NumberOf(Item, 'y');
      Faces[I].Width := NumberOf(Item, 'width');
      Faces[I].Height := NumberOf(Item, 'height');
      Faces[I].Score := NumberOf(Item, 'score');
    end;
    Marks := MarksOfFaces(Faces, Width, Height);
    AddMark(Marks, RectOf(Line.Find('drawn')), Width, Height);
    Result := Length(Marks) = Line.Find('marks').Count;
    if not Result then Exit;
    for I := 0 to High(Marks) do
    begin
      Item := Line.Find('marks')[I];
      Result := Result and (Marks[I].Id = NumberOf(Item, 'id')) and Marks[I].IsCovered and
        (Marks[I].IsSure = Item.Find('sure').AsBoolean) and
        SameRect(Item.Find('box'), Marks[I].Box) and
        (CoverBlock(Marks[I].Box) = NumberOf(Line.Find('boxes')[I], 'block')) and
        SameRect(Line.Find('boxes')[I].Find('sticker'), StickerBox(Marks[I].Box));
    end;
    I := MarkAt(Marks, PointOf(Line.Find('at')).X, PointOf(Line.Find('at')).Y);
    if I >= 0 then
      I := Marks[I].Id
    else
      I := 0;
    Result := Result and (I = NumberOf(Line, 'hit'));
  end
  else if Kind = 'style' then
  begin
    Style := FirstNoteStyle(Width, Height);
    Result := SameStyle(Line.Find('first'));
    Style := FirstMarkerStyle(Width, Height);
    Result := Result and SameStyle(Line.Find('marker'));
  end
  else if Kind = 'stitch' then
  begin
    SetLength(Widths, Line.Find('photos').Count);
    SetLength(Heights, Length(Widths));
    for I := 0 to High(Widths) do
    begin
      Widths[I] := Round(NumberOf(Line.Find('photos')[I], 'width'));
      Heights[I] := Round(NumberOf(Line.Find('photos')[I], 'height'));
    end;
    Plan.Down := Line.Find('plan').Find('down').AsBoolean;
    Plan.Gap := Round(NumberOf(Line.Find('plan'), 'gap'));
    Places := StitchLayout(Widths, Heights, Plan, W, H);
    Result := (W = NumberOf(Line.Find('result'), 'width')) and
      (H = NumberOf(Line.Find('result'), 'height'));
    for I := 0 to High(Places) do
      Result := Result and SameRect(Line.Find('result').Find('places')[I], Places[I]);
  end
  else if Kind = 'size' then
  begin
    Job := PhotoJob;
    Job.Size := pzPercent;
    Job.SizeValue := Round(NumberOf(Line.Find('size'), 'percent'));
    if TextIn(Line.Find('size'), 'kind') = 'longest' then
    begin
      Job.Size := pzLongest;
      Job.SizeValue := Round(NumberOf(Line.Find('size'), 'pixels'));
    end;
    SizeAfter(Round(NumberOf(Line.Find('photo'), 'width')), Round(NumberOf(Line.Find('photo'),
      'height')), Job, W, H);
    Result := (W = NumberOf(Line.Find('result'), 'width')) and
      (H = NumberOf(Line.Find('result'), 'height'));
  end;
end;

procedure TestGolden(const FileName: string);
var
  Lines: TStringList;
  Line: TJson;
  I: Integer;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(FileName);
    for I := 0 to Lines.Count - 1 do
    begin
      Line := TJson.Parse(Lines[I]);
      try
        Check(SameLine(Line), Format('line %d: %s', [I + 1, Copy(Lines[I], 1, 300)]));
      finally
        Line.Free;
      end;
    end;
  finally
    Lines.Free;
  end;
end;

{ The page }

function Widget: THeadlessWidget;
begin
  Result := View.Widget as THeadlessWidget;
end;

function Plain(Width, Height: Integer; Color: LongWord): TBitmapData;
var
  I: Integer;
begin
  Result := NewBitmap(Width, Height);
  for I := 0 to Width * Height - 1 do
  begin
    Result.Px[I * 4] := Color shr 16 and 255;
    Result.Px[I * 4 + 1] := Color shr 8 and 255;
    Result.Px[I * 4 + 2] := Color and 255;
    Result.Px[I * 4 + 3] := 255;
  end;
end;

function PixelAt(const B: TBitmapData; X, Y: Integer): string;
var
  P: PByte;
begin
  P := B.Row(Y) + X * 4;
  Result := Format('%.2x%.2x%.2x%.2x', [P[0], P[1], P[2], P[3]]);
end;

function Pixel(X, Y: Integer): string;
begin
  Result := PixelAt(View.Session.Composite, X, Y);
end;

procedure Start(Width: Integer = 400; Height: Integer = 300);
begin
  View.LoadFromBitmap(Plain(Width, Height, $4080C0));
  View.SetFocus;
  Watcher.Said := '';
end;

function At(X, Y: Double): TPoint;
begin
  Result := View.ToView(FloatPoint(X, Y));
end;

procedure Drag(X1, Y1, X2, Y2: Double; Shift: TShiftState = []; IsHeld: Boolean = False);
var
  P, Q: TPoint;
begin
  P := At(X1, Y1);
  Q := At(X2, Y2);
  Widget.Host.MouseMove(Shift, P.X, P.Y);
  Widget.Host.MouseDown(mbLeft, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseMove([ssLeft] + Shift, (P.X + Q.X) div 2, (P.Y + Q.Y) div 2);
  Widget.Host.MouseMove([ssLeft] + Shift, Q.X, Q.Y);
  if not IsHeld then
    Widget.Host.MouseUp(mbLeft, Shift, Q.X, Q.Y);
end;

procedure Click(X, Y: Double);
var
  P: TPoint;
begin
  P := At(X, Y);
  Widget.Host.MouseMove([], P.X, P.Y);
  Widget.Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  Widget.Host.MouseUp(mbLeft, [], P.X, P.Y);
end;

procedure Press(Key: Word; Shift: TShiftState = []);
begin
  Widget.UserKey(Key, Shift);
end;

function LayerCount: Integer;
begin
  Result := Length(View.Session.Document.Layers);
end;

function Note: TImageNote;
begin
  if not View.SelectedNote(Result) then
    Result := Default(TImageNote);
end;

procedure Paint;
var
  Context: TRecordingContext;
begin
  Context := TRecordingContext.Create;
  try
    Widget.Host.Paint(Context);
  finally
    Context.Free;
  end;
end;

procedure TestWindow;
var
  Was: TFloatPoint;
begin
  Start;
  Check((View.Scale = 1) and (View.PictureWidth = 400), 'a small picture is not enlarged');
  Check(View.ToView(FloatPoint(200, 150)) = Point(View.ClientWidth div 2, View.ClientHeight div 2),
    'it lies in the middle');
  Check(View.Modified, 'a new picture is not saved yet');
  Start(4000, 1000);
  Check(View.Scale < 0.3, 'a large picture fits in');
  Was := View.ToPicture(300, 350);
  View.Zoom(8, 300, 350);
  Check((Abs(View.ToPicture(300, 350).X - Was.X) < 0.01) and
    (Abs(View.ToPicture(300, 350).Y - Was.Y) < 0.01), 'the place under the mouse stays');
  View.Scale := 1000;
  Check(View.Scale = 32, 'there is an end');
  Paint;
  View.ZoomToFit;
  Check(View.Scale < 0.3, 'all of it again');
  Paint;
  Check(View.PaintedAt(View.ClientWidth div 2, View.ClientHeight div 2) = RGB($40, $80, $C0),
    'its color is on the screen');
  Start;
  View.Apply('[{"op":"removeBackground","tolerance":10}]');
  Paint;
  Check(not View.IsOpaque, 'a JPEG cannot show it');
  Check((View.PaintedAt(View.ClientWidth div 2, View.ClientHeight div 2) = clWhite) or
    (View.PaintedAt(View.ClientWidth div 2, View.ClientHeight div 2) = RGB(220, 220, 220)),
    'squares where it is clear');
end;

procedure TestSteps;
begin
  Start;
  View.Tool := itCrop;
  Drag(400, 300, 300, 200);
  Check((Round(View.CropBox.Width) = 300) and (Round(View.CropBox.Height) = 200),
    'the corner of the frame moves');
  Drag(100, 100, 150, 120);
  Check((Round(View.CropBox.X) = 50) and (Round(View.CropBox.Y) = 20), 'the whole frame moves');
  Press(vkReturn);
  Check((View.PictureWidth = 300) and (View.PictureHeight = 200), 'it is cropped');
  Check(View.Tool = itLook, 'the tool is put down');
  View.Undo;
  Check(View.PictureWidth = 400, 'undone');
  View.Redo;
  Check(View.PictureWidth = 300, 'done again');
  View.Tool := itCrop;
  View.CropRatio := 1;
  Check(Near(View.CropBox.Width, View.CropBox.Height), 'a square');
  Press(vkEscape);
  Check((View.Tool = itLook) and (View.PictureWidth = 300), 'Escape changes nothing');

  Start;
  View.TryOut(TJson.Parse('[{"op":"brightnessContrast","brightness":40,"contrast":0}]'));
  Check(View.IsTrying and (View.Session.Position = 0), 'only tried out');
  Check(Pixel(5, 5) = '4080C0FF', 'the picture has not changed');
  Paint;
  Check(View.PaintedAt(View.ClientWidth div 2, View.ClientHeight div 2) <> RGB($40, $80, $C0),
    'but it is seen');
  View.Undo;
  Check(not View.IsTrying, 'undo ends the trial first');
  View.TryOut(TJson.Parse('[{"op":"brightnessContrast","brightness":40,"contrast":0}]'));
  View.Tool := itTurn;
  Check((View.Session.Position = 1) and not View.IsTrying, 'another tool applies it');
  View.Apply('[{"op":"rotate","degrees":90}]');
  Check((View.PictureWidth = 300) and (View.PictureHeight = 400), 'turned');
  Check(not View.Apply('[{"op":"crop","x":0,"y":0,"width":0,"height":5}]') and
    (Watcher.Said <> ''), 'a step that cannot be is told');
end;

procedure TestNotes;
var
  Was: TImageNote;
  Style: TNoteStyle;
begin
  Start;
  View.Tool := itArrow;
  Drag(50, 50, 150, 100);
  Check((LayerCount = 2) and (Note.Kind = nkArrow) and (Round(Note.Finish.X) = 150),
    'an arrow, which is selected');
  Check(View.Session.StepCount = 1, 'one step');
  Drag(150, 100, 200, 200);
  Check((LayerCount = 2) and (Round(Note.Finish.Y) = 200) and (Round(Note.At.X) = 50),
    'its head is pulled elsewhere');
  Drag(125, 125, 145, 125);
  Check((Round(Note.At.X) = 70) and (Round(Note.Finish.X) = 220), 'all of it moves');
  Drag(300, 200, 360, 205, [ssShift]);
  Check((LayerCount = 3) and (Abs(Note.At.Y - Note.Finish.Y) < 0.01), 'Shift makes it even');
  Click(20, 280);
  Check(LayerCount = 3, 'a click alone draws nothing');
  View.Tool := itBox;
  Drag(230, 20, 260, 90, [ssShift]);
  Check(Near(Note.Finish.X - Note.At.X, 70), 'Shift makes a square');
  Style := View.NoteStyle;
  Style.Color := '#1971c2';
  View.SetStyle(Style, False);
  Check(View.Session.StepCount = 5, 'the slider still moves');
  View.SetStyle(Style);
  Check((View.Session.StepCount = 6) and (Note.Color = '#1971c2'), 'its color is another one');
  Press(vkDelete);
  Check((LayerCount = 3) and (View.Selected = 0), 'deleted');
  View.Undo;
  Check(LayerCount = 4, 'and there again');

  Start;
  View.Tool := itNumber;
  Click(100, 100);
  Click(200, 100);
  Check((LayerCount = 3) and (Note.Value = 2), 'numbers go on');
  View.SetNumber(7);
  Check(Note.Value = 7, 'another number');

  Start;
  View.Tool := itText;
  Click(100, 100);
  Check(View.IsTyping and View.Memo.Visible, 'the user can write at once');
  View.Memo.Text := '첫 줄'#10'둘째';
  View.Memo.Modified := True;
  Check(View.Modified, 'what is typed counts');
  Click(300, 250);
  Check(not View.IsTyping and (LayerCount = 2), 'a click elsewhere only ends the typing');
  CheckText('첫 줄'#10'둘째', Note.Text, 'the words are in it');
  Was := Note;
  View.EditText;
  Check(View.IsTyping, 'typing again');
  View.EndEdit;
  Check((View.Session.StepCount = 1) and SameNote(Was, Note), 'nothing changed, so no step');
  View.EditText;
  View.Memo.Text := '';
  View.EndEdit;
  Check(LayerCount = 1, 'a text without words goes');
  Click(100, 100);
  View.EndEdit;
  Check(LayerCount = 1, 'and one that never had any does not come');
end;

procedure TestStrokes;
begin
  Start;
  View.Tool := itPen;
  Drag(50, 50, 200, 50);
  Check(Pixel(120, 50) = 'E03131FF', 'a line of the pen');
  Check(LayerCount = 1, 'it is in the photo');
  View.Tool := itMarker;
  Drag(50, 150, 200, 150);
  Check((Pixel(120, 150) <> '4080C0FF') and (Pixel(120, 150) <> 'FFD43BFF'),
    'the marker lets the photo through');
  View.Tool := itErase;
  Drag(50, 250, 200, 250);
  Check((View.Session.StepCount = 3) and View.IsOpaque, 'what is rubbed out is filled in');
  View.Tool := itMosaic;
  Drag(40, 40, 210, 70);
  Check((View.Session.StepCount = 4) and (Pixel(120, 50) <> 'E03131FF'), 'blocks over a region');
  View.MosaicBrush := True;
  Drag(40, 140, 210, 140);
  Check(View.Session.StepCount = 5, 'blocks under a brush');
  View.MosaicBrush := False;
end;

procedure TestFaces;
var
  Marks: TFaceMarks;
  Cover: TFaceCover;
begin
  Start;
  View.Tool := itFaces;
  Check(not View.KnowsFaces, 'they are looked for');
  View.WaitForFaces;
  Check(View.KnowsFaces and (View.Faces = nil), 'there are none');
  Drag(100, 100, 180, 200);
  Check((Length(View.Faces) = 1) and View.Faces[0].IsCovered, 'one is drawn by hand');
  Check(View.Modified and (View.Session.Position = 0), 'covers that are seen count as a change');
  Click(140, 150);
  Check(not View.Faces[0].IsCovered, 'a click shows it');
  Click(140, 150);
  Cover := View.Cover;
  Cover.Kind := ckSticker;
  View.Cover := Cover;
  Paint;
  Marks := View.Faces;
  View.Settle;
  Check((View.Session.StepCount = 1) and (View.Tool = itLook), 'they are covered for good');
  Check(Pixel(140, 150) <> '4080C0FF', 'nothing of the face is left');
  View.Tool := itFaces;
  View.WaitForFaces;
  View.SetFaces(Marks);
  View.Undo;
  Check((View.Tool = itLook) and (View.Session.Position = 1), 'undo puts the covers away first');
  { Another tool while the search still runs }
  View.Tool := itFaces;
  View.Tool := itPen;
  View.Tool := itFaces;
  View.WaitForFaces;
  Check(View.KnowsFaces, 'the second search counts');
  View.Tool := itLook;
end;

procedure TestFiles;
var
  Choice: TImageSaveChoice;
  Name: string;
begin
  Start;
  View.Tool := itArrow;
  Drag(50, 50, 150, 100);
  View.Tool := itLook;
  Name := Folder + 'one.png';
  Choice := View.UsualChoice;
  View.SaveToFile(Name, Choice);
  Check(not View.Modified, 'saved');
  Choice.Format := ifJpeg;
  Choice.MostBytes := 3000;
  Check(Length(View.Encoded(Choice).Data) <= 3000, 'as small as asked for');
  View.LoadFromFile(Name);
  Check(not View.Modified and (View.PictureWidth = 400) and (LayerCount = 1) and
    (View.SizeBytes > 0), 'opened again');
  View.Apply('[{"op":"flip","axis":"horizontal"}]');
  Check(View.Modified, 'changed');
  View.Undo;
  Check(not View.Modified, 'and as it was in the file');
  View.CopyToClipboard;
  Check(Length((Backend as THeadlessBackend).ClipboardPicture) > 100, 'copied');
  Press(vkRight);
  Press(vkNext);
  Press(vkLeft);
  Check(Watcher.Steps = 1, 'to the pictures before and after');
  try
    View.LoadFromBytes(BytesOf('no picture'));
    Check(False, 'no picture');
  except
    on E: EImageError do
      CheckText('PNG, JPEG, WebP, GIF, BMP 이미지가 아닙니다.', ImageProblem(E), 'told');
  end;
  Check(View.PictureWidth = 400, 'the picture stays');
end;

procedure Save(const Name: string; const Data: TBytes);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(Folder + Name, fmCreate);
  try
    Stream.WriteBuffer(Data[0], Length(Data));
  finally
    Stream.Free;
  end;
end;

function Encoded(const Picture: TBitmapData; Format: TImageFormat): TBytes;
var
  Session: TImageSession;
begin
  Session := TImageSession.CreateFrom(Picture);
  try
    Result := Session.Encode(Format);
  finally
    Session.Free;
  end;
end;

function SizeOfFile(const Name: string): string;
var
  Session: TImageSession;
  Stream: TFileStream;
  Data: TBytes;
begin
  if not FileExists(Name) then Exit('none');
  Stream := TFileStream.Create(Name, fmOpenRead);
  try
    SetLength(Data, Stream.Size);
    Stream.ReadBuffer(Data[0], Length(Data));
  finally
    Stream.Free;
  end;
  Session := TImageSession.Open(Data);
  try
    Result := Format('%dx%d', [Session.Document.Width, Session.Document.Height]);
  finally
    Session.Free;
  end;
end;

procedure TestPhotos;
var
  List: TPhotoList;
  Names: TStringList;
  Job: TPhotoJob;
  Plan: TStitchPlan;
  Marks: TFaceMarks;
begin
  ForceDirectories(Folder + 'many');
  Save('many/사진 10.png', Encoded(Plain(300, 100, $102030), ifPng));
  Save('many/사진 2.jpg', Encoded(Plain(100, 200, $C0C0C0), ifJpeg));
  Save('many/broken.png', BytesOf('nothing at all'));
  Save('many/plan.drawio.png', Encoded(Plain(10, 10, 0), ifPng));
  Names := TStringList.Create;
  List := TPhotoList.Create(True);
  try
    PicturesIn(Folder + 'many', Names);
    CheckText('broken.png|사진 2.jpg|사진 10.png', StringReplace(Trim(Names.Text), LineEnding, '|',
      [rfReplaceAll]), 'the pictures of a folder');
    Check(List.Add([Folder + 'many/사진 10.png', Folder + 'many/broken.png', Folder +
      'many/사진 2.jpg', Folder + 'many/사진 10.png']) = 3, 'each once');
    List.Finish;
    Check((List.ReadyCount = 2) and (List[1].State = psUnreadable), 'one cannot be read');
    Check((List[0].Width = 300) and (List[0].Thumb.Width = 192), 'the small picture');
    AddMark(Marks, ImageRect(10, 10, 40, 40), 300, 100);
    List.SetMarks(0, Marks);
    Job := PhotoJob;
    Job.Covers := True;
    List.StartSaving(Folder, '얼굴 가린 사진', Job);
    List.Finish;
    Check((List.Saved = 2) and (List.Failed.Count = 0), 'both are written');
    CheckText('300x100', SizeOfFile(List.Folder + '/사진 10.png'), 'into the new folder');
    Job := PhotoJob;
    Job.Size := pzPercent;
    Job.SizeValue := 50;
    Job.Format := ifWebp;
    List.StartSaving(Folder, '얼굴 가린 사진', Job);
    List.Finish;
    CheckText('얼굴 가린 사진 (2)', ExtractFileName(List.Folder), 'another folder each time');
    CheckText('50x100', SizeOfFile(List.Folder + '/사진 2.webp'), 'half as large');
    Save('many/사진 2.jpg', Encoded(Plain(100, 201, $C0C0C0), ifJpeg));
    List.StartSaving(Folder, 'x', Job);
    List.Finish;
    CheckText('사진 2.jpg', Trim(List.Failed.Text), 'a photo that has changed is left out');
    List.Remove(2);
    List.Add([Folder + 'many/사진 2.jpg']);
    List.Finish;
    Plan.Down := True;
    Plan.Gap := 10;
    Plan.GapColor := '#ff0000';
    List.StartStitching(Plan);
    List.Finish;
    CheckText('300x712', Format('%dx%d', [List.Result.Width, List.Result.Height]), 'put together');
    CheckText('FF0000FF', PixelAt(List.Result, 150, 105), 'with a gap');
    CheckText('102030FF', PixelAt(List.Result, 150, 50), 'the first one is on top');
  finally
    List.Free;
    Names.Free;
  end;
end;

procedure RemoveAll(const Path: string);
var
  Found: TSearchRec;
begin
  if FindFirst(Path + '*', faAnyFile, Found) = 0 then
    repeat
      if (Found.Name = '.') or (Found.Name = '..') then Continue;
      if Found.Attr and faDirectory <> 0 then
        RemoveAll(Path + Found.Name + '/')
      else
        SysUtils.DeleteFile(Path + Found.Name);
    until FindNext(Found) <> 0;
  FindClose(Found);
  RemoveDir(Path);
end;

begin
  if ParamCount < 1 then
  begin
    WriteLn('ImageViewTests golden-image-notes.jsonl');
    Halt(2);
  end;
  Application.Initialize;
  Folder := IncludeTrailingPathDelimiter(GetTempFileName);
  SysUtils.DeleteFile(ExcludeTrailingPathDelimiter(Folder));
  ForceDirectories(Folder);
  Watcher := TWatcher.Create;
  Form := TForm.CreateNew(nil);
  Form.SetBounds(0, 0, 1000, 700);
  View := TImageView.Create(Form);
  View.Parent := Form;
  View.Align := alClient;
  View.OnStep := Watcher.Step;
  View.OnProblem := Watcher.Problem;
  Form.Show;
  TestGolden(ParamStr(1));
  TestWindow;
  TestSteps;
  TestNotes;
  TestStrokes;
  TestFaces;
  TestFiles;
  TestPhotos;
  Form.Free;
  Watcher.Free;
  RemoveAll(Folder);
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
