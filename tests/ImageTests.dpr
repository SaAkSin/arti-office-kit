{ Compares what this program makes of picture files and of lists of steps with packages/image-engine.
  The results of that are in golden-image.jsonl, and those of its own tests in its folder. After that
  come the parts that only this program has.

    ImageTests golden-image.jsonl folder-of-the-repository }
program ImageTests;

{$mode delphi}{$H+}

uses
  {$ifdef unix}cwstring,{$endif}
  Classes, SysUtils, StrUtils, Math, Office.Json, Office.Drawio.Xml, Office.Pdf.Filters,
  Office.Image.Bitmap, Office.Image.Filters, Office.Image.Document, Office.Image.Codec,
  Office.Image.Session, Office.Image.Webp, Office.Image.Faces;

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

function FromBase64(const Text: string): TBytes;
begin
  DecodeBase64(Text, Result);
end;

function PictureOf(Value: TJson): TBitmapData;
begin
  Result := BitmapFrom(Trunc(Value.Find('width').AsNumber), Trunc(Value.Find('height').AsNumber),
    ZlibUnpack(FromBase64(TextOf(Value.Find('px')))));
end;

{ How far apart two pictures are: the largest difference of one color, and the mean. Points that are
  clear in both have no color. }
procedure Compare(const A, B: TBitmapData; out Most: Integer; out Mean: Double);
var
  I, C, D: Integer;
  Sum: Int64;
begin
  Most := 0;
  Mean := 0;
  if (A.Width <> B.Width) or (A.Height <> B.Height) then
  begin
    Most := 999;
    Mean := 999;
    Exit;
  end;
  Sum := 0;
  for I := 0 to A.Width * A.Height - 1 do
  begin
    if (A.Px[I * 4 + 3] = 0) and (B.Px[I * 4 + 3] = 0) then Continue;
    for C := 0 to 3 do
    begin
      D := Abs(A.Px[I * 4 + C] - B.Px[I * 4 + C]);
      Most := Max(Most, D);
      Inc(Sum, D);
    end;
  end;
  Mean := Sum / Length(A.Px);
end;

procedure Near(const Found, Wanted: TBitmapData; Limit: Integer; MeanLimit: Double;
  const What: string);
var
  Most: Integer;
  Mean: Double;
begin
  Compare(Found, Wanted, Most, Mean);
  Check((Most <= Limit) and (Mean <= MeanLimit), Format('%s: %d, %.3f on average (%d x %d, not %d x %d)',
    [What, Most, Mean, Found.Width, Found.Height, Wanted.Width, Wanted.Height]));
end;

const
  ErrorNames: array[TImageError] of string = ('unsupported_format', 'damaged', 'out_of_memory',
    'invalid_command', 'out_of_range', 'unknown_layer', 'unknown_resource', 'encode_failed',
    'cannot_fit');

procedure TestFile(Line: TJson);
var
  Name: string;
  Source: TImageSource;
  Found: TBitmapData;
  Limit: Integer;
begin
  Name := Line.Find('name').AsString;
  try
    Found := DecodeImage(FromBase64(Line.Find('data').AsString), Source);
  except
    on E: Exception do
    begin
      Check(False, Name + ': ' + E.Message);
      Exit;
    end;
  end;
  { The two readers of JPEG files round in other places. }
  Limit := 0;
  if StartsStr('jpeg', Name) then
    Limit := 12;
  Near(Found, PictureOf(Line), Limit, 0.8 * Ord(Limit > 0), Name);
  Check(FormatNames[Source.Format] = TextOf(Member(Line.Find('source'), 'format')), Name + ' format');
  Check(Source.IsAnimated = Member(Line.Find('source'), 'animated').AsBoolean, Name + ' animated');
  Check(Source.IsDeep = Member(Line.Find('source'), 'deep').AsBoolean, Name + ' deep');
end;

{ The layers and steps as the engine describes them }
procedure SameInfo(Session: TImageSession; Info: TJson; const What: string);
var
  I: Integer;
  Text: string;
  L: TJson;
begin
  Text := '';
  for I := 0 to High(Session.Document.Layers) do
    with Session.Document.Layers[I] do
      Text := Text + Format('%d %s %s %.4f %d %d %d %d %s;', [Id, Name, BoolToStr(IsVisible, True),
        Opacity, X, Y, Bitmap.Width, Bitmap.Height, Meta]);
  for I := 0 to Info.Find('layers').Count - 1 do
  begin
    L := Info.Find('layers')[I];
    if I = 0 then
      Text := Text + '|';
    Text := Text + Format('%d %s %s %.4f %d %d %d %d %s;', [Trunc(L.Find('id').AsNumber),
      L.Find('name').AsString, BoolToStr(L.Find('visible').AsBoolean, True),
      L.Find('opacity').AsNumber, Trunc(L.Find('x').AsNumber), Trunc(L.Find('y').AsNumber),
      Trunc(L.Find('width').AsNumber), Trunc(L.Find('height').AsNumber), TextOf(L.Find('meta'))]);
  end;
  I := Pos('|', Text);
  Check(Copy(Text, 1, I - 1) = Copy(Text, I + 1, MaxInt), What + ' layers '#10 +
    ReplaceStr(Text, '|', #10));
  Check((Session.Position = Info.Find('position').AsNumber) and
    (Session.Head = Info.Find('head').AsNumber) and
    (Session.StepCount = Info.Find('history').Count), What + ' steps');
end;

procedure TestSteps(Line: TJson; Number: Integer);
var
  Session: TImageSession;
  I, Limit: Integer;
  Step, Wanted: TJson;
  Error, What: string;
  Index: Integer;
begin
  Session := TImageSession.CreateFrom(PictureOf(Line.Find('start')));
  try
    for I := 0 to Line.Find('resources').Count - 1 do
      Session.AddResource(PictureOf(Line.Find('resources')[I]));
    { So little that states have to be made again }
    if Odd(Number) then
      Session.KeptBytes := 9000;
    for I := 0 to Line.Find('list').Count - 1 do
    begin
      Step := Line.Find('list')[I];
      Wanted := Line.Find('results')[I];
      What := Format('line %d, step %d %s', [Number, I, Copy(Step.ToText, 1, 250)]);
      Error := '';
      Index := -1;
      try
        if TextOf(Step) = 'undo' then
          Session.Undo
        else if TextOf(Step) = 'redo' then
          Session.Redo
        else
          Session.Apply('step', Step.Clone);
      except
        on E: EImageError do
        begin
          Error := ErrorNames[E.Code];
          Index := E.Index;
        end;
      end;
      Check(Error = TextOf(Wanted.Find('error')), What + ' gives ' + Error + ', not ' +
        TextOf(Wanted.Find('error')));
      if Wanted.Find('error') <> nil then
      begin
        { The engine finds unknown fields before it starts. }
        Check((Index = Wanted.Find('index').AsNumber) or (Error = 'invalid_command'),
          What + ' index');
        Continue;
      end;
      SameInfo(Session, Wanted.Find('info'), What);
      Limit := 1;
      { Differences grow with every step. }
      if (I > 0) or (Step.Count > 1) then
        Limit := 6;
      Near(Session.Composite, PictureOf(Wanted), Limit, 0.05, What);
    end;
  finally
    Session.Free;
  end;
end;

procedure TestPreview(Line: TJson; Number: Integer);
var
  Session: TImageSession;
  I: Integer;
begin
  Session := TImageSession.CreateFrom(PictureOf(Line.Find('start')));
  try
    for I := 0 to Line.Find('resources').Count - 1 do
      Session.AddResource(PictureOf(Line.Find('resources')[I]));
    Near(Session.Preview(Line.Find('commands'), Trunc(Line.Find('maxSide').AsNumber)),
      PictureOf(Line.Find('result')), 2, 0.1, Format('preview %d %s', [Number,
      Copy(Line.Find('commands').ToText, 1, 200)]));
  finally
    Session.Free;
  end;
end;

procedure TestWithin(Line: TJson);
var
  Session: TImageSession;
  Fitted: TFittedImage;
  Kind, F: TImageFormat;
  Name: string;
  Source: TImageSource;
  Back: TBitmapData;
  Most: Integer;
  Ratio: Double;
begin
  Name := Line.Find('format').AsString;
  Kind := ifNone;
  for F := ifPng to ifWebp do
    if FormatNames[F] = Name then
      Kind := F;
  Session := TImageSession.CreateFrom(PictureOf(Line.Find('start')));
  try
    Most := Trunc(Line.Find('maxBytes').AsNumber);
    Fitted := Session.EncodeWithin(Kind, Most);
    Check(Length(Fitted.Data) <= Most, Name + ' within');
    Ratio := Fitted.Width / Line.Find('width').AsNumber;
    Check(Abs(Ratio - 1) < 0.08, Format('%s within: %d x %d', [Name, Fitted.Width, Fitted.Height]));
    Back := DecodeImage(Fitted.Data, Source);
    Check((Back.Width = Fitted.Width) and (Back.Height = Fitted.Height), Name + ' within, read');
    Ratio := Length(Session.Encode(Kind)) / Line.Find('whole').AsNumber;
    { The original packs PNG files less. }
    Check((Ratio > 0.5) and (Ratio < 1.1), Format('%s: %.3f times as large', [Name, Ratio]));
  finally
    Session.Free;
  end;
end;

procedure TestGolden(const FileName: string);
var
  Lines: TStringList;
  I: Integer;
  Line: TJson;
  Kind: string;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(FileName);
    for I := 0 to Lines.Count - 1 do
    begin
      Line := TJson.Parse(Lines[I]);
      try
        Kind := Line.Find('kind').AsString;
        if Kind = 'file' then
          TestFile(Line)
        else if Kind = 'steps' then
          TestSteps(Line, I + 1)
        else if Kind = 'preview' then
          TestPreview(Line, I + 1)
        else
          TestWithin(Line);
      finally
        Line.Free;
      end;
    end;
  finally
    Lines.Free;
  end;
end;

function LoadText(const FileName: string): string;
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(FileName, fmOpenRead or fmShareDenyNone);
  try
    SetLength(Result, Stream.Size);
    Stream.ReadBuffer(Result[1], Length(Result));
  finally
    Stream.Free;
  end;
end;

function FromHex(const Text: string): TBytes;
var
  I: Integer;
begin
  SetLength(Result, Length(Text) div 2);
  for I := 0 to High(Result) do
    Result[I] := StrToInt('$' + Copy(Text, I * 2 + 1, 2));
end;

{ What ImageFilters.js answered }
procedure TestFilters(const Folder: string);
var
  All, Line, Args: TJson;
  I, Limit: Integer;
  Name: string;
  B, Wanted: TBitmapData;

  function Arg(Index: Integer): Double;
  begin
    Result := Args[Index].AsNumber;
  end;

begin
  All := TJson.Parse(LoadText(Folder + 'golden.json'));
  try
    for I := 0 to All.Count - 1 do
    begin
      Line := All[I];
      Name := Line.Find('filter').AsString;
      Args := Line.Find('args');
      B := BitmapFrom(Trunc(Line.Find('width').AsNumber), Trunc(Line.Find('height').AsNumber),
        FromHex(Line.Find('input').AsString));
      Wanted := BitmapFrom(B.Width, B.Height, FromHex(Line.Find('output').AsString));
      Limit := 1;
      if Name = 'brightnessContrast' then
      begin
        BrightnessContrast(B, Arg(0), Arg(1));
        Limit := 0;
      end
      else if Name = 'mosaic' then
      begin
        Mosaic(B, Trunc(Arg(0)));
        Limit := 0;
      end
      else if Name = 'hueSaturation' then
        HueSaturation(B, Arg(0), Arg(1), Arg(2))
      else if Name = 'sepia' then
        Sepia(B)
      else if Name = 'sharpen' then
        Sharpen(B, Arg(0))
      else
        Check(False, 'unknown filter ' + Name);
      Near(B, Wanted, Limit, 1, Format('filter %d %s', [I, Name]));
    end;
  finally
    All.Free;
  end;
end;

{ The numbers that ONNX Runtime gave for the same network }
procedure TestFaceNet(const Folder: string);
var
  All, Level: TJson;
  Input: TPlanes;
  Levels: TFaceLevels;
  Seed: Int64;
  C, X, Y, I, J, Places: Integer;
  Worst: Double;
begin
  All := TJson.Parse(LoadText(Folder + 'faces-golden.json'));
  try
    Input := NewPlanes(3, Trunc(All.Find('width').AsNumber), Trunc(All.Find('height').AsNumber));
    Seed := 7;
    for C := 0 to 2 do
      for Y := 0 to Input.Height - 1 do
        for X := 0 to Input.Width - 1 do
        begin
          Seed := (Seed * 1103515245 + 12345) and $7FFFFFFF;
          Input.Row(C, Y)[X] := (X * 2 + Y * (C + 1) + (Seed shr 16) and 63) mod 256;
        end;
    Levels := RunFaceNet(Input);
    for I := 0 to 2 do
    begin
      Level := All.Find('levels')[I];
      Places := Level.Find('cls').Count;
      Worst := 0;
      for J := 0 to Places - 1 do
      begin
        Worst := Max(Worst, Abs(Levels[I].IsFace[J] - Level.Find('cls')[J].AsNumber));
        Worst := Max(Worst, Abs(Levels[I].IsThing[J] - Level.Find('obj')[J].AsNumber));
        for C := 0 to 3 do
          Worst := Max(Worst, Abs(Levels[I].Place.Data[C * Places + J] -
            Level.Find('bbox')[J * 4 + C].AsNumber));
      end;
      Check((Length(Levels[I].IsFace) = Places) and (Worst < 2E-3), Format('faces, level %d: %g',
        [I, Worst]));
    end;
  finally
    All.Free;
  end;
end;

procedure Disc(var B: TBitmapData; CX, CY, RX, RY: Double; Color: LongWord);
var
  X, Y: Integer;
begin
  for Y := 0 to B.Height - 1 do
    for X := 0 to B.Width - 1 do
      if Sqr((X - CX) / RX) + Sqr((Y - CY) / RY) <= 1 then
        PLongWord(B.Row(Y) + X * 4)^ := Color or $FF000000;
end;

{ A head with hair, eyes, brows, a nose and a mouth. Colors are blue, green and red. }
procedure DrawFace(var B: TBitmapData; X, Y, R: Double);
var
  Side: Integer;
  At: Double;
begin
  Disc(B, X, Y - R * 0.25, R * 1.12, R * 1.2, $1C2232);
  Disc(B, X, Y + R * 0.1, R * 0.92, R * 1.15, $96B2E2);
  for Side := 0 to 1 do
  begin
    At := X + (2 * Side - 1) * R * 0.38;
    Disc(B, At, Y - R * 0.32, R * 0.24, R * 0.05, $242A3C);
    Disc(B, At, Y - R * 0.08, R * 0.19, R * 0.1, $F5F8FA);
    Disc(B, At, Y - R * 0.08, R * 0.09, R * 0.1, $181C28);
  end;
  Disc(B, X, Y + R * 0.3, R * 0.13, R * 0.1, $7892C8);
  Disc(B, X, Y + R * 0.66, R * 0.34, R * 0.1, $4A4AB0);
end;

procedure TestFaces;
const
  People: array[0..3, 0..2] of Double = ((300, 330, 170), (800, 300, 60), (1050, 320, 30),
    (1300, 700, 16));
var
  B: TBitmapData;
  Faces: TImageFaces;
  I, J, Seen: Integer;
begin
  B := NewBitmap(1500, 900);
  FillDWord(B.Px[0], 1500 * 900, $FFD6CDBA);
  Faces := FindFaces(B);
  Check(Faces = nil, 'no face on plain paper');
  for I := 0 to 3 do
    DrawFace(B, People[I, 0], People[I, 1], People[I, 2]);
  Faces := FindFaces(B);
  Check(Length(Faces) = 4, Format('%d faces', [Length(Faces)]));
  for I := 0 to 3 do
  begin
    Seen := 0;
    for J := 0 to High(Faces) do
      if (Hypot(Faces[J].X + Faces[J].Width / 2 - People[I, 0],
        Faces[J].Y + Faces[J].Height / 2 - People[I, 1]) < People[I, 2] / 2) and
        (Abs(Faces[J].Width / (People[I, 2] * 2) - 0.85) < 0.35) then
        Inc(Seen);
    Check(Seen = 1, Format('face %d was found %d times', [I, Seen]));
  end;
end;

{ Writing a file and reading it again }
procedure TestWriting;
var
  B, Back: TBitmapData;
  Source, Found: TImageSource;
  F: TImageFormat;
  I, W, H, Round: Integer;
  Data, Cut: TBytes;
  Name: string;
begin
  Source.Format := ifJpeg;
  Source.IsAnimated := False;
  Source.IsDeep := False;
  SetLength(Source.Icc, 150000);
  for I := 0 to High(Source.Icc) do
    Source.Icc[I] := I * 7 mod 251;
  Source.Exif := BytesOf('II*'#0#8#0#0#0#0#0#0#0#0#0'hello');
  RandSeed := 5;
  for Round := 0 to 11 do
  begin
    W := 1 + Random(60);
    H := 1 + Random(40);
    if Round = 11 then
      W := 5000;
    B := NewBitmap(W, H);
    for I := 0 to W * H - 1 do
      case Round mod 4 of
        0: PLongWord(@B.Px[I * 4])^ := Random($7FFFFFFF) xor LongWord(Random($7FFF)) shl 17;
        1: PLongWord(@B.Px[I * 4])^ := $FF000000 or LongWord(I div 9 mod 256) * $10203;
        2: PLongWord(@B.Px[I * 4])^ := $FFA0B0C0;
      else
        PLongWord(@B.Px[I * 4])^ := LongWord(I mod 200 + 50) shl 24 or LongWord(Random(4)) * $404040;
      end;
    for F := ifPng to ifWebp do
    begin
      Name := Format('%s %d', [FormatNames[F], Round]);
      Data := EncodeImage(B, F, 100, Source, True);
      Back := DecodeImage(Data, Found);
      if F <> ifJpeg then
        Near(Back, B, 0, 0, Name);
      Check((Back.Width = W) and (Back.Height = H) and (Found.Format = F), Name + ' size');
      Check((Length(Found.Icc) = Length(Source.Icc)) and CompareMem(@Found.Icc[0], @Source.Icc[0],
        Length(Source.Icc)), Name + ' profile');
      Check(StringOf(Found.Exif) = StringOf(Source.Exif), Name + ' camera data');
      DecodeImage(EncodeImage(B, F, 80, Source, False), Found);
      Check((Found.Exif = nil) and (Found.Icc <> nil), Name + ' without camera data');
      { Files that are cut off or changed must not do more than fail. }
      for I := 1 to 12 do
      begin
        Cut := Copy(Data, 0, Random(Length(Data)));
        if Odd(I) then
        begin
          Cut := Copy(Data);
          Cut[12 + Random(Length(Cut) - 12)] := Random(256);
          Cut[Length(Cut) - 1 - Random(Min(Length(Cut) - 1, 500))] := Random(256);
        end;
        try
          DecodeImage(Cut, Found);
        except
          on E: EImageError do ;
        end;
      end;
    end;
  end;
end;

{ Damaged files of every kind }
procedure TestDamaged(const FileName: string);
var
  Lines: TStringList;
  Line: TJson;
  I, J: Integer;
  Data, Cut: TBytes;
  Source: TImageSource;
  Failed: string;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(FileName);
    Failed := '';
    for I := 0 to Lines.Count - 1 do
    begin
      Line := TJson.Parse(Lines[I]);
      try
        if Line.Find('kind').AsString <> 'file' then Continue;
        Data := FromBase64(Line.Find('data').AsString);
        for J := 1 to 60 do
        begin
          if J mod 3 = 0 then
            Cut := Copy(Data, 0, Random(Length(Data)))
          else
          begin
            Cut := Copy(Data);
            Cut[Random(Length(Cut))] := Random(256);
            Cut[Random(Min(Length(Cut), 200))] := Random(256);
          end;
          try
            DecodeImage(Cut, Source);
          except
            on E: EImageError do ;
            on E: Exception do
              Failed := Failed + ' ' + Line.Find('name').AsString + ': ' + E.ClassName + ' ' +
                E.Message + ';';
          end;
        end;
      finally
        Line.Free;
      end;
    end;
    Check(Failed = '', 'damaged files:' + Copy(Failed, 1, 600));
  finally
    Lines.Free;
  end;
end;

{ One small copy of the photo in the camera data }
procedure TestThumbnails;
var
  Exif: TBytes;
begin
  Exif := BytesOf('maker'#255#216#255#224'face'#255#217'lens');
  DropThumbnails(Exif);
  Check(StringOf(Exif) = 'maker' + StringOfChar(#0, 10) + 'lens', 'small copies');
end;

begin
  if ParamCount < 2 then
  begin
    WriteLn('ImageTests golden-image.jsonl folder-of-the-repository');
    Halt(2);
  end;
  DefaultFormatSettings.DecimalSeparator := '.';
  TestGolden(ParamStr(1));
  TestFilters(ParamStr(2) + '/packages/image-engine/rust/tests/');
  TestFaceNet(ParamStr(2) + '/packages/image-engine/rust/tests/');
  TestFaces;
  { A damaged size costs much time otherwise. }
  MostPixelBytes := 1 shl 26;
  TestWriting;
  TestDamaged(ParamStr(1));
  TestThumbnails;
  WriteLn(Format('ImageTests: %d checks, %d failed', [Checks, Failures]));
  if Failures > 0 then
    Halt(1);
end.
