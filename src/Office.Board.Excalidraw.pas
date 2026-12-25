{ Whiteboards from drawings of Excalidraw: .excalidraw, and PNG and SVG files that carry their
  drawing with them. From excalidraw.rs and excalidraw_extract.rs of packages/whiteboard-engine. }
unit Office.Board.Excalidraw;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Math, Office.Json, Office.Board.Model, Office.Board.Archive;

{ The drawing as JSON. Raises EBoardError. }
function ExcalidrawScene(const Data: TBytes; const FileName: string): string;
{ A board with one page. Skipped is how many parts of the drawing it has nothing for. Raises
  EBoardError. }
function ImportExcalidraw(const Data: TBytes; const FileName, BoardId, PageId, Title: string;
  out Skipped: Integer): TBoardArchive;

implementation

uses
  Office.ZipGate, Office.ZipArchive, Office.Drawio.Xml;

const
  Keyword = 'application/vnd.excalidraw+json';
  MaxSceneBytes = 50 * 1024 * 1024;

procedure Broken(const Message: string);
begin
  raise EBoardError.Create('invalid_excalidraw', Message);
end;

procedure NoScene(const Message: string);
begin
  raise EBoardError.Create('no_excalidraw_scene', Message);
end;

{ Data with the head and the sum of zlib around it }
function Inflated(const Data: TBytes; From: Integer): TBytes;
var
  Seen: Int64;
  Crc: LongWord;
begin
  Result := nil;
  if Length(Data) - From < 6 then
    Broken('failed to inflate compressed Excalidraw payload');
  case InflateRaw(@Data[From + 2], Length(Data) - From - 6, MaxSceneBytes, True, Result, Seen,
    Crc) of
    irTooLarge: Broken('Excalidraw payload exceeds size limit');
    irCorrupt: Broken('failed to inflate compressed Excalidraw payload');
  end;
end;

function Decoded(const Text: string): TBytes;
begin
  if not DecodeBase64(Text, Result) then
    Broken('invalid base64 in Excalidraw payload');
end;

function CheckedText(const Data: TBytes): string;
begin
  Result := TextOfBytes(Data);
  if not IsStrictUtf8(Result) then
    Broken('Excalidraw payload is not valid UTF-8');
end;

{ A scene, or a record with the scene packed in it }
function Unwrapped(const Text: string): string;
var
  Wrapper: TJson;
  Encoding, Encoded: string;
  Wide: UnicodeString;
  Data: TBytes;
  I: Integer;
begin
  Result := Trim(Text);
  if Result = '' then
    Broken('empty Excalidraw payload');
  try
    Wrapper := TJson.Parse(Result);
  except
    on EJsonError do
      Exit;
  end;
  try
    if not IsText(Member(Wrapper, 'encoded')) then
      Exit;
    Encoding := TextIn(Wrapper, 'encoding');
    if (TextIn(Wrapper, 'version') <> '2') and (Encoding = '') then
      Exit;
    Encoded := TextIn(Wrapper, 'encoded');
    if Encoding = 'bstring' then
    begin
      { Every character stands for one byte. }
      Wide := UTF8Decode(Encoded);
      SetLength(Data, Length(Wide));
      for I := 1 to Length(Wide) do
      begin
        if Ord(Wide[I]) > 255 then
          Broken('invalid byte-string code point in Excalidraw payload');
        Data[I - 1] := Ord(Wide[I]);
      end;
    end
    else if Encoding = 'base64' then
      Data := Decoded(Trim(Encoded))
    else
      Data := BytesOfText(Encoded);
    if FlagIn(Wrapper, 'compressed') then
      Data := Inflated(Data, 0);
    Result := CheckedText(Data);
  finally
    Wrapper.Free;
  end;
end;

function FromPng(const Data: TBytes): string;
var
  At, Size, Finish, Start, I: Integer;
  Kind, Name: string;
  Packed_: Boolean;

  { The place behind the next zero }
  function BehindZero(From: Integer): Integer;
  begin
    Result := From;
    while (Result < Finish) and (Data[Result] <> 0) do
      Inc(Result);
    if Result >= Finish then
      Broken('malformed PNG text chunk');
    Inc(Result);
  end;

begin
  At := 8;
  while At + 12 <= Length(Data) do
  begin
    if Data[At] > 127 then
      Break;
    Size := (Data[At] shl 24) or (Data[At + 1] shl 16) or (Data[At + 2] shl 8) or Data[At + 3];
    SetString(Kind, PAnsiChar(@Data[At + 4]), 4);
    Start := At + 8;
    if Int64(Start) + Size + 4 > Length(Data) then
      Break;
    Finish := Start + Size;
    if (Kind = 'tEXt') or (Kind = 'iTXt') then
    begin
      I := Start;
      while (I < Finish) and (Data[I] <> 0) do
        Inc(I);
      SetString(Name, PAnsiChar(@Data[Start]), I - Start);
      if (I < Finish) and (Name = Keyword) then
      begin
        Inc(I);
        if Kind = 'tEXt' then
          Exit(Unwrapped(CheckedText(Copy(Data, I, Finish - I))));
        if Finish - I < 2 then
          Broken('truncated PNG iTXt Excalidraw chunk');
        Packed_ := Data[I] = 1;
        { Behind the language, and the keyword in that language }
        I := BehindZero(BehindZero(I + 2));
        if Packed_ then
          Exit(Unwrapped(CheckedText(Inflated(Copy(Data, I, Finish - I), 0))));
        Exit(Unwrapped(CheckedText(Copy(Data, I, Finish - I))));
      end;
    end
    else if Kind = 'IEND' then
      Break;
    At := Finish + 4;
  end;
  NoScene('PNG file does not contain an embedded Excalidraw scene');
end;

function WithoutSpaces(const Text: string): string;
var
  I, Count: Integer;
begin
  SetLength(Result, Length(Text));
  Count := 0;
  for I := 1 to Length(Text) do
    if Text[I] > ' ' then
    begin
      Inc(Count);
      Result[Count] := Text[I];
    end;
  SetLength(Result, Count);
end;

function FromSvg(const Data: TBytes): string;
const
  First = '<!-- payload-start -->';
  Last = '<!-- payload-end -->';
var
  Text: string;
  At: Integer;
begin
  Text := CheckedText(Data);
  At := Pos(First, Text);
  if At = 0 then
    NoScene('SVG file does not contain an embedded Excalidraw scene');
  Delete(Text, 1, At + Length(First) - 1);
  At := Pos(Last, Text);
  if At = 0 then
    Broken('unterminated Excalidraw payload marker in SVG');
  Text := WithoutSpaces(Copy(Text, 1, At - 1));
  if Text = '' then
    NoScene('empty Excalidraw payload in SVG');
  Result := Unwrapped(CheckedText(Decoded(Text)));
end;

function ExcalidrawScene(const Data: TBytes; const FileName: string): string;
var
  I: Integer;
begin
  if (Length(Data) >= 8) and (Data[0] = $89) and (Data[1] = Ord('P')) and (Data[2] = Ord('N')) and
    (Data[3] = Ord('G')) then
    Exit(FromPng(Data));
  I := 0;
  while (I < Length(Data)) and (Data[I] in [9, 10, 12, 13, 32]) do
    Inc(I);
  if SameText(ExtractFileExt(FileName), '.svg') or
    ((I < Length(Data)) and (Data[I] = Ord('<'))) then
    Exit(FromSvg(Data));
  Result := Unwrapped(CheckedText(Data));
end;

function LineStyleOf(const Name: string): string;
begin
  if (Name = 'dashed') or (Name = 'dotted') then
    Result := Name
  else
    Result := 'solid';
end;

function HeadOf(Value: TJson): string;
var
  Name: string;
begin
  Name := TextOf(Value, 'none');
  if Name = 'none' then
    Result := 'none'
  else if (Name = 'triangle') or (Name = 'triangle_outline') then
    Result := 'triangle'
  else if (Name = 'dot') or (Name = 'circle') or (Name = 'circle_outline') then
    Result := 'circle'
  else
    Result := 'arrow';
end;

function IsSet(Value: TJson): Boolean;
begin
  Result := (Value <> nil) and (Value.Kind <> jkNull);
end;

type
  TSceneImporter = class
  private
    FScene, FObjects, FBound, FNames: TJson;
    FArchive: TBoardArchive;
    FPageId: string;
    FPictures, FSkipped: Integer;
    FWaiting: TList;
    function IdOf(Part: TJson; Number: Integer; const Prefix: string): string;
    function GroupOf(Part: TJson): string;
    procedure Emit(const Id, Kind, Group: string; const Frame: TBoardRect; Rotation: Double;
      Props: TJson);
    procedure TakePart(Part: TJson; Number: Integer);
    procedure TakeLine(Part: TJson; Number: Integer);
    procedure Letters(Props: TJson; const Text: string; Size, Align: TJson);
    procedure Run;
  end;

function TSceneImporter.IdOf(Part: TJson; Number: Integer; const Prefix: string): string;
begin
  Result := TextIn(Part, 'id');
  if Result = '' then
    Result := Prefix + IntToStr(Number)
  else
    Result := 'ex-' + Result;
end;

function TSceneImporter.GroupOf(Part: TJson): string;
var
  List: TJson;
begin
  Result := '';
  List := Part.Find('groupIds');
  if IsList(List) and (List.Count > 0) and IsText(List[0]) then
    Result := 'ex-grp-' + List[0].AsString;
end;

procedure TSceneImporter.Emit(const Id, Kind, Group: string; const Frame: TBoardRect;
  Rotation: Double; Props: TJson);
var
  Made: TJson;
begin
  Made := FObjects.Add(TJson.CreateObject);
  Made.Put('id', Id);
  Made.Put('pageId', FPageId);
  Made.Put('kind', Kind);
  Made.Put('orderKey', '');
  Made.Put('x', Frame.X);
  Made.Put('y', Frame.Y);
  Made.Put('width', Frame.W);
  Made.Put('height', Frame.H);
  Made.Put('rotation', Rotation);
  if Group <> '' then
    Made.Put('groupId', Group);
  Made.Put('props', Props);
end;

procedure TSceneImporter.Letters(Props: TJson; const Text: string; Size, Align: TJson);
begin
  Props.Put('text', PlainToRich(Text));
  if IsNumber(Size) then
    Props.Put('fontSize', Size.AsNumber);
  if (TextOf(Align) = 'left') or (TextOf(Align) = 'center') or (TextOf(Align) = 'right') then
    Props.Put('align', TextOf(Align));
end;

procedure TSceneImporter.TakePart(Part: TJson; Number: Integer);
var
  Kind, RawId, Id, Url, Picture: string;
  Frame: TBoardRect;
  Rotation: Double;
  Props, Bound, Points, Forces, List, Item: TJson;
  Data: TBytes;
  I: Integer;
begin
  Kind := TextIn(Part, 'type', 'unknown');
  RawId := TextIn(Part, 'id');
  Id := IdOf(Part, Number, 'ex-');
  Frame := BoardRect(NumberOf(Part, 'x'), NumberOf(Part, 'y'),
    Max(Abs(NumberOf(Part, 'width', 120)), 1), Max(Abs(NumberOf(Part, 'height', 80)), 1));
  Rotation := RadToDeg(NumberOf(Part, 'angle'));
  if (Kind = 'arrow') or (Kind = 'line') then
  begin
    FWaiting.Add(Part);
    Exit;
  end;
  Props := TJson.CreateObject;
  if (Kind = 'rectangle') or (Kind = 'diamond') or (Kind = 'ellipse') then
  begin
    if Kind <> 'rectangle' then
      Props.Put('shape', Kind)
    else if IsSet(Part.Find('roundness')) then
      Props.Put('shape', 'rounded_rectangle')
    else
      Props.Put('shape', 'rectangle');
    Props.Put('fill', TextIn(Part, 'backgroundColor', 'transparent'));
    Props.Put('stroke', TextIn(Part, 'strokeColor', '#1E293B'));
    Props.Put('strokeWidth', Max(NumberOf(Part, 'strokeWidth', 2), 0.5));
    Props.Put('lineStyle', LineStyleOf(TextIn(Part, 'strokeStyle')));
    Bound := FBound.Find(RawId);
    Letters(Props, TextIn(Bound, 'text'), Member(Bound, 'fontSize'), Member(Bound, 'textAlign'));
    Emit(Id, 'shape', GroupOf(Part), Frame, Rotation, Props);
  end
  else if Kind = 'text' then
  begin
    Letters(Props, TextIn(Part, 'text'), Part.Find('fontSize'), Part.Find('textAlign'));
    if IsText(Part.Find('strokeColor')) then
      Props.Put('color', TextIn(Part, 'strokeColor'));
    Emit(Id, 'text', GroupOf(Part), Frame, Rotation, Props);
  end
  else if Kind = 'freedraw' then
  begin
    Points := TJson.CreateArray;
    Props.Put('points', Points);
    List := Part.Find('points');
    Forces := Part.Find('pressures');
    if IsList(List) then
      for I := 0 to List.Count - 1 do
        if IsList(List[I]) and (List[I].Count >= 2) then
        begin
          Item := Points.Add(TJson.CreateArray);
          Item.Add(TJson.CreateNumber(List[I][0].AsNumber));
          Item.Add(TJson.CreateNumber(List[I][1].AsNumber));
          if IsList(Forces) and (I < Forces.Count) and IsNumber(Forces[I]) then
            Item.Add(TJson.CreateNumber(Forces[I].AsNumber))
          else
            Item.Add(TJson.CreateNumber(0.5));
        end;
    if Points.Count = 0 then
    begin
      Props.Free;
      Inc(FSkipped);
      Exit;
    end;
    Props.Put('tool', 'pen');
    Props.Put('color', TextIn(Part, 'strokeColor', '#1E293B'));
    Props.Put('width', Max(NumberOf(Part, 'strokeWidth', 2), 1));
    Props.Put('opacity', EnsureRange(NumberOf(Part, 'opacity', 100) / 100, 0.05, 1));
    Emit(Id, 'stroke', GroupOf(Part), Frame, Rotation, Props);
  end
  else if Kind = 'image' then
  begin
    Url := TextIn(Member(FScene.Find('files'), TextIn(Part, 'fileId')), 'dataURL');
    I := Pos(',', Url);
    Data := nil;
    if (Copy(Url, 1, 5) = 'data:') and (I > 0) and
      (Pos(';base64', LowerCase(Copy(Url, 1, I))) > 0) and
      not DecodeBase64(WithoutSpaces(Copy(Url, I + 1, MaxInt)), Data) then
      Data := nil;
    Picture := '';
    if Length(Data) > 0 then
      try
        Inc(FPictures);
        Picture := 'ex-img-' + IntToStr(FPictures);
        FArchive.AddImage(Picture, Data);
      except
        on EBoardError do
          Picture := '';
      end;
    if Picture = '' then
    begin
      Props.Free;
      Inc(FSkipped);
      Exit;
    end;
    Props.Put('resourceId', Picture);
    Emit(Id, 'image', GroupOf(Part), Frame, Rotation, Props);
  end
  else if Kind = 'frame' then
  begin
    Props.Put('shape', 'rectangle');
    Props.Put('fill', 'transparent');
    Props.Put('stroke', '#94A3B8');
    Props.Put('strokeWidth', 1.5);
    Props.Put('lineStyle', 'dashed');
    Props.Put('text', PlainToRich(''));
    Emit(Id, 'shape', GroupOf(Part), Frame, 0, Props);
    if Trim(TextIn(Part, 'name')) <> '' then
    begin
      Props := TJson.CreateObject;
      Props.Put('text', PlainToRich(TextIn(Part, 'name')));
      Props.Put('fontSize', 14);
      Props.Put('color', '#475569');
      Props.Put('align', 'left');
      Emit(Id + '-title', 'text', GroupOf(Part), BoardRect(Frame.X, Frame.Y - 26,
        EnsureRange(Frame.W, 120, 320), 24), 0, Props);
    end;
  end
  else
  begin
    Props.Free;
    Inc(FSkipped);
    Exit;
  end;
  if RawId <> '' then
    FNames.Put(RawId, Id);
end;

procedure TSceneImporter.TakeLine(Part: TJson; Number: Integer);
var
  Props, List, Ways, Bound: TJson;
  Points: TBoardPoints;
  X, Y: Double;
  I: Integer;

  procedure PutEnd(const Key, Binding: string; const Point: TBoardPoint);
  var
    Made: TJson;
    Target: string;
  begin
    Made := TJson.CreateObject;
    Target := TextIn(FNames, TextIn(Part.Find(Binding), 'elementId'));
    if Target <> '' then
      Made.Put('objectId', Target)
    else
    begin
      Made.Put('x', Point.X);
      Made.Put('y', Point.Y);
    end;
    Props.Put(Key, Made);
  end;

begin
  X := NumberOf(Part, 'x');
  Y := NumberOf(Part, 'y');
  Points := nil;
  List := Part.Find('points');
  if IsList(List) then
    for I := 0 to List.Count - 1 do
      if IsList(List[I]) and (List[I].Count >= 2) and IsNumber(List[I][0]) and
        IsNumber(List[I][1]) then
        Points := Concat(Points, [BoardPoint(X + List[I][0].AsNumber, Y + List[I][1].AsNumber)]);
  if Points = nil then
    Points := [BoardPoint(X, Y), BoardPoint(X + NumberOf(Part, 'width', 100),
      Y + NumberOf(Part, 'height'))];
  Props := TJson.CreateObject;
  PutEnd('start', 'startBinding', Points[0]);
  PutEnd('end', 'endBinding', Points[High(Points)]);
  if FlagIn(Part, 'elbowed') then
    Props.Put('routing', 'elbow')
  else if IsSet(Part.Find('roundness')) and (Length(Points) > 2) then
    Props.Put('routing', 'curved')
  else
    Props.Put('routing', 'straight');
  Props.Put('startHead', HeadOf(Part.Find('startArrowhead')));
  if Part.Find('endArrowhead') <> nil then
    Props.Put('endHead', HeadOf(Part.Find('endArrowhead')))
  else if TextIn(Part, 'type') = 'arrow' then
    Props.Put('endHead', 'arrow')
  else
    Props.Put('endHead', 'none');
  Props.Put('color', TextIn(Part, 'strokeColor', '#1E293B'));
  Props.Put('strokeWidth', Max(NumberOf(Part, 'strokeWidth', 2), 0.5));
  Props.Put('lineStyle', LineStyleOf(TextIn(Part, 'strokeStyle')));
  Bound := FBound.Find(TextIn(Part, 'id'));
  if Bound <> nil then
    Props.Put('label', PlainToRich(TextIn(Bound, 'text')));
  if Length(Points) > 2 then
  begin
    Ways := TJson.CreateArray;
    Props.Put('waypoints', Ways);
    for I := 1 to High(Points) - 1 do
      with Ways.Add(TJson.CreateObject) do
      begin
        Put('x', Points[I].X);
        Put('y', Points[I].Y);
      end;
  end;
  Emit(IdOf(Part, Number, 'ex-conn-'), 'connector', GroupOf(Part), BoardRect(0, 0, 0, 0), 0,
    Props);
end;

procedure TSceneImporter.Run;
var
  I: Integer;
  Parts, Part: TJson;
  Key: string;
  Live: TList;
begin
  Parts := FScene.Find('elements');
  Live := TList.Create;
  try
    for I := 0 to Parts.Count - 1 do
    begin
      Part := Parts[I];
      if not IsRecord(Part) or FlagIn(Part, 'isDeleted') then
        Continue;
      if (TextIn(Part, 'type') = 'text') and (TextIn(Part, 'containerId') <> '') then
        FBound.Put(TextIn(Part, 'containerId'), Part.Clone)
      else
        Live.Add(Part);
    end;
    for I := 0 to Live.Count - 1 do
      TakePart(TJson(Live[I]), I);
  finally
    Live.Free;
  end;
  { Lines come after everything that they can hold on to. }
  for I := 0 to FWaiting.Count - 1 do
    TakeLine(TJson(FWaiting[I]), I);
  Key := '';
  for I := 0 to FObjects.Count - 1 do
  begin
    Key := OrderBetween(Key, '');
    FObjects[I].Put('orderKey', Key);
  end;
end;

function ImportExcalidraw(const Data: TBytes; const FileName, BoardId, PageId, Title: string;
  out Skipped: Integer): TBoardArchive;
var
  Importer: TSceneImporter;
  Doc: TJson;
  Ground: string;
begin
  Skipped := 0;
  Result := nil;
  Importer := TSceneImporter.Create;
  try
    try
      Importer.FScene := TJson.Parse(ExcalidrawScene(Data, FileName));
    except
      on E: EJsonError do
        Broken('invalid Excalidraw JSON: ' + E.Message);
    end;
    if TextIn(Importer.FScene, 'type', 'excalidraw') <> 'excalidraw' then
      Broken('unexpected Excalidraw scene type');
    if not IsList(Member(Importer.FScene, 'elements')) then
      Broken('Excalidraw scene missing ''elements'' array');
    Doc := NewBoard(BoardId, PageId, Title);
    Ground := TextIn(Importer.FScene.Find('appState'), 'viewBackgroundColor');
    if (Trim(Ground) <> '') and (Ground <> 'transparent') then
      BoardPages(Doc)[0].Find('background').Put('color', Ground);
    Result := TBoardArchive.CreateNew(Doc);
    try
      Importer.FArchive := Result;
      Importer.FPageId := PageId;
      Importer.FObjects := BoardObjects(Result.Doc);
      Importer.FBound := TJson.CreateObject;
      Importer.FNames := TJson.CreateObject;
      Importer.FWaiting := TList.Create;
      Importer.Run;
      ValidateBoard(Result.Doc);
      Skipped := Importer.FSkipped;
    except
      Result.Free;
      raise;
    end;
  finally
    Importer.FWaiting.Free;
    Importer.FNames.Free;
    Importer.FBound.Free;
    Importer.FScene.Free;
    Importer.Free;
  end;
end;

end.
