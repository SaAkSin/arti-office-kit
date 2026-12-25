{ A whiteboard as a JSON document: its pages, the objects on them and the pictures that they use.
  From model.rs, ordering.rs, rich_text.rs, table.rs, bounds.rs and image_format.rs of
  packages/whiteboard-engine.

  Fields that are not known stay in it. }
unit Office.Board.Model;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Math, Office.Json;

const
  BoardSchemaVersion = 1;
  BoardPaperColor = '#FFFFFF';
  BoardFreeWidth = 1920;
  BoardFreeHeight = 1080;
  { Left around the objects of a page without edges when it is exported }
  BoardFreeMargin = 48;
  MaxBoardTableRows = 100;
  MaxBoardTableColumns = 50;
  MaxBoardImageSide = 100000;

type
  { Code is the name that the original has for it. }
  EBoardError = class(Exception)
  public
    Code: string;
    constructor Create(const ACode, AMessage: string);
  end;

  TBoardPoint = record
    X, Y: Double;
  end;
  TBoardPoints = array of TBoardPoint;

  TBoardRect = record
    X, Y, W, H: Double;
    function Right: Double;
    function Bottom: Double;
    function Center: TBoardPoint;
    function Contains(AX, AY: Double): Boolean;
    function Meets(const Other: TBoardRect): Boolean;
  end;
  TBoardRects = array of TBoardRect;

  TImageHeader = record
    { image/png, image/jpeg, image/gif or image/webp }
    Mime: string;
    Width, Height: Integer;
    function Extension: string;
  end;

  TStrokePoint = record
    X, Y, Pressure: Double;
  end;
  TStrokePoints = array of TStrokePoint;

function BoardPoint(X, Y: Double): TBoardPoint;
function BoardRect(X, Y, W, H: Double): TBoardRect;
function UnionRect(const A, B: TBoardRect): TBoardRect;

{ Keys that sort pages and objects, and always leave room for one between two }
function IsOrderKey(const Key: string): Boolean;
function OrderBetween(const Before, After: string): string;

{ Rich text: paragraphs with runs }
function PlainToRich(const Text: string): TJson;
function RichToPlain(Rich: TJson): string;
function IsRichText(Value: TJson): Boolean;
function RichHasMark(Rich: TJson; const Mark: string): Boolean;
{ These give a new text, which belongs to the caller. }
function ToggledMark(Rich: TJson; const Mark: string): TJson;
function RichWithColor(Rich: TJson; const Color: string): TJson;
{ Other words with the look of the first run }
function RichWithText(Rich: TJson; const Text: string): TJson;

{ Tables }
function NewTableProps(Rows, Columns: Integer; HeaderRow: Boolean): TJson;
{ The table with rows, cols, headerRow, fontSize and cells of the patch. Belongs to the caller. }
function PatchedTable(Table, Patch: TJson): TJson;
function CellKey(Table: TJson; Row, Column: Integer): string;
function CellText(Table: TJson; Row, Column: Integer): string;

{ The size of a format. False for a format that is unknown. }
function FormatSize(const Format: string; out Width, Height: Double): Boolean;
function NewBoard(const Id, PageId, Title: string): TJson;
{ Raises EBoardError for a document that the original would refuse }
procedure ValidateBoard(Doc: TJson);
{ The same document with its known fields first, and the ones that may be missing filled in }
function CanonicalBoard(Doc: TJson): TJson;
function PrettyJson(Value: TJson): string;

{ Reading }
function NumberOf(Value: TJson; const Key: string; Default: Double = 0): Double;
function TextIn(Value: TJson; const Key: string; const Default: string = ''): string;
function FlagIn(Value: TJson; const Key: string): Boolean;
function BoardPages(Doc: TJson): TJson;
function BoardObjects(Doc: TJson): TJson;
function FindById(List: TJson; const Id: string): TJson;
function IndexById(List: TJson; const Id: string): Integer;
function FindPage(Doc: TJson; const Id: string): TJson;
function FindObject(Doc: TJson; const Id: string): TJson;
{ The objects of a page from the lowest to the highest. The list belongs to the caller. }
function PageObjects(Doc: TJson; const PageId: string): TList;
function FrameOf(Item: TJson): TBoardRect;
{ Where the end of a connector is. False when it holds on to an object that is gone. }
function EndPoint(Doc, AnEnd: TJson; out Point: TBoardPoint): Boolean;
{ What an object covers, turned as it is }
function ExtentOf(Doc, Item: TJson): TBoardRect;
{ What is exported of a page }
function PageBounds(Doc: TJson; const PageId: string; Margin: Double = BoardFreeMargin): TBoardRect;
function RotatedBounds(const Frame: TBoardRect; Degrees: Double): TBoardRect;

function StrokePoints(Props: TJson): TStrokePoints;
{ PNG, JPEG, GIF and WebP by what is in them }
function ReadImageHeader(const Data: TBytes; out Header: TImageHeader): Boolean;

implementation

const
  Digits62 = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz';

constructor EBoardError.Create(const ACode, AMessage: string);
begin
  inherited Create(AMessage);
  Code := ACode;
end;

function TBoardRect.Right: Double;
begin
  Result := X + W;
end;

function TBoardRect.Bottom: Double;
begin
  Result := Y + H;
end;

function TBoardRect.Center: TBoardPoint;
begin
  Result := BoardPoint(X + W / 2, Y + H / 2);
end;

function TBoardRect.Contains(AX, AY: Double): Boolean;
begin
  Result := (AX >= X) and (AY >= Y) and (AX <= X + W) and (AY <= Y + H);
end;

function TBoardRect.Meets(const Other: TBoardRect): Boolean;
begin
  Result := (X <= Other.X + Other.W) and (Other.X <= X + W) and (Y <= Other.Y + Other.H) and
    (Other.Y <= Y + H);
end;

function TImageHeader.Extension: string;
begin
  if Mime = 'image/jpeg' then
    Result := 'jpg'
  else
    Result := Copy(Mime, 7, 10);
end;

function BoardPoint(X, Y: Double): TBoardPoint;
begin
  Result.X := X;
  Result.Y := Y;
end;

function BoardRect(X, Y, W, H: Double): TBoardRect;
begin
  Result.X := X;
  Result.Y := Y;
  Result.W := W;
  Result.H := H;
end;

function UnionRect(const A, B: TBoardRect): TBoardRect;
begin
  Result.X := Min(A.X, B.X);
  Result.Y := Min(A.Y, B.Y);
  Result.W := Max(A.Right, B.Right) - Result.X;
  Result.H := Max(A.Bottom, B.Bottom) - Result.Y;
end;

{ Order keys }

function DigitOf(C: Char; Default: Integer): Integer;
begin
  Result := Pos(C, Digits62) - 1;
  if Result < 0 then
    Result := Default;
end;

function IsOrderKey(const Key: string): Boolean;
var
  I: Integer;
begin
  Result := Key <> '';
  for I := 1 to Length(Key) do
    if Pos(Key[I], Digits62) = 0 then
      Exit(False);
end;

function OrderBetween(const Before, After: string): string;
var
  I, Low, High: Integer;
begin
  if (Before = '') and (After = '') then
    Exit('V');
  if (Before <> '') and (After <> '') and (CompareStr(Before, After) >= 0) then
    Exit(Before + 'V');
  Result := '';
  for I := 1 to Max(Length(Before), Length(After)) + 1 do
  begin
    Low := 0;
    if I <= Length(Before) then
      Low := DigitOf(Before[I], 0);
    High := 62;
    if I <= Length(After) then
      High := DigitOf(After[I], 61);
    if Low + 1 < High then
      Exit(Result + Digits62[(Low + High) div 2 + 1]);
    if I <= Length(Before) then
      Result := Result + Digits62[Low + 1]
    else if After <> '' then
      Result := Result + '0'
    else
      Exit(Result + 'V');
  end;
  Result := Result + 'V';
end;

{ Rich text }

function NewRun(const Text: string): TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('text', Text);
end;

function PlainToRich(const Text: string): TJson;
var
  Clean, Line: string;
  Paragraphs, Paragraph, Runs: TJson;
  At: Integer;
  Last: Boolean;
begin
  Clean := StringReplace(StringReplace(Text, #13#10, #10, [rfReplaceAll]), #13, #10,
    [rfReplaceAll]);
  Result := TJson.CreateObject;
  Paragraphs := TJson.CreateArray;
  Result.Put('paragraphs', Paragraphs);
  repeat
    At := Pos(#10, Clean);
    Last := At = 0;
    if Last then
      Line := Clean
    else
    begin
      Line := Copy(Clean, 1, At - 1);
      Delete(Clean, 1, At);
    end;
    Paragraph := Paragraphs.Add(TJson.CreateObject);
    Runs := TJson.CreateArray;
    Paragraph.Put('runs', Runs);
    if Line <> '' then
      Runs.Add(NewRun(Line));
  until Last;
end;

function RichToPlain(Rich: TJson): string;
var
  I, J: Integer;
  Paragraphs, Runs: TJson;
begin
  Result := '';
  Paragraphs := Member(Rich, 'paragraphs');
  if not IsList(Paragraphs) then
    Exit;
  for I := 0 to Paragraphs.Count - 1 do
  begin
    if I > 0 then
      Result := Result + #10;
    Runs := Member(Paragraphs[I], 'runs');
    if IsList(Runs) then
      for J := 0 to Runs.Count - 1 do
        Result := Result + TextIn(Runs[J], 'text');
  end;
end;

function IsOptional(Value: TJson; Kind: TJsonKind): Boolean;
begin
  Result := (Value = nil) or (Value.Kind in [jkNull, Kind]);
end;

function IsOneOf(Value: TJson; const Names: array of string): Boolean;
var
  I: Integer;
begin
  Result := False;
  if IsText(Value) then
    for I := 0 to High(Names) do
      if Value.AsString = Names[I] then
        Exit(True);
end;

function IsAlign(Value: TJson): Boolean;
begin
  Result := (Value = nil) or (Value.Kind = jkNull) or
    IsOneOf(Value, ['left', 'center', 'right']);
end;

function IsRichText(Value: TJson): Boolean;
var
  I, J: Integer;
  Paragraphs, Runs, Run: TJson;
begin
  Paragraphs := Member(Value, 'paragraphs');
  Result := IsList(Paragraphs);
  if not Result then
    Exit;
  for I := 0 to Paragraphs.Count - 1 do
  begin
    if not IsRecord(Paragraphs[I]) or not IsAlign(Paragraphs[I].Find('align')) then
      Exit(False);
    Runs := Paragraphs[I].Find('runs');
    if Runs = nil then
      Continue;
    if not IsList(Runs) then
      Exit(False);
    for J := 0 to Runs.Count - 1 do
    begin
      Run := Runs[J];
      if not IsRecord(Run) or not IsText(Run.Find('text')) or
        not IsOptional(Run.Find('bold'), jkBoolean) or
        not IsOptional(Run.Find('italic'), jkBoolean) or
        not IsOptional(Run.Find('underline'), jkBoolean) or
        not IsOptional(Run.Find('strike'), jkBoolean) or
        not IsOptional(Run.Find('code'), jkBoolean) or
        not IsOptional(Run.Find('color'), jkString) then
        Exit(False);
    end;
  end;
end;

function RichHasMark(Rich: TJson; const Mark: string): Boolean;
var
  I, J: Integer;
  Paragraphs, Runs: TJson;
  Any: Boolean;
begin
  Any := False;
  Paragraphs := Member(Rich, 'paragraphs');
  if IsList(Paragraphs) then
    for I := 0 to Paragraphs.Count - 1 do
    begin
      Runs := Member(Paragraphs[I], 'runs');
      if IsList(Runs) then
        for J := 0 to Runs.Count - 1 do
          if TextIn(Runs[J], 'text') <> '' then
          begin
            Any := True;
            if not FlagIn(Runs[J], Mark) then
              Exit(False);
          end;
    end;
  Result := Any;
end;

{ A copy of the text in which every run can be changed }
function CopyRich(Rich: TJson): TJson;
begin
  if IsRichText(Rich) then
    Result := Rich.Clone
  else
    Result := PlainToRich('');
end;

function ToggledMark(Rich: TJson; const Mark: string): TJson;
var
  I, J: Integer;
  Turn: Boolean;
  Paragraphs, Runs: TJson;
begin
  Turn := not RichHasMark(Rich, Mark);
  Result := CopyRich(Rich);
  Paragraphs := Result.Find('paragraphs');
  for I := 0 to Paragraphs.Count - 1 do
  begin
    Runs := Paragraphs[I].Find('runs');
    if IsList(Runs) then
      for J := 0 to Runs.Count - 1 do
        if Turn then
          Runs[J].Put(Mark, True)
        else
          Runs[J].Remove(Mark);
  end;
end;

function RichWithColor(Rich: TJson; const Color: string): TJson;
var
  I, J: Integer;
  Paragraphs, Runs: TJson;
begin
  Result := CopyRich(Rich);
  Paragraphs := Result.Find('paragraphs');
  for I := 0 to Paragraphs.Count - 1 do
  begin
    Runs := Paragraphs[I].Find('runs');
    if IsList(Runs) then
      for J := 0 to Runs.Count - 1 do
        Runs[J].Put('color', Color);
  end;
end;

function RichWithText(Rich: TJson; const Text: string): TJson;
const
  Marks: array[0..3] of string = ('bold', 'italic', 'underline', 'strike');
var
  I, M: Integer;
  Paragraphs, First, Runs, Sample, Run: TJson;
  Align, Color: string;
begin
  First := nil;
  Sample := nil;
  Paragraphs := Member(Rich, 'paragraphs');
  if IsList(Paragraphs) and (Paragraphs.Count > 0) then
    First := Paragraphs[0];
  Align := TextIn(First, 'align');
  Runs := Member(First, 'runs');
  if IsList(Runs) and (Runs.Count > 0) then
    Sample := Runs[0];
  Color := TextIn(Sample, 'color');
  Result := PlainToRich(Text);
  Paragraphs := Result.Find('paragraphs');
  for I := 0 to Paragraphs.Count - 1 do
  begin
    if Align <> '' then
      Paragraphs[I].Put('align', Align);
    Runs := Paragraphs[I].Find('runs');
    if Runs.Count = 0 then
      Continue;
    Run := Runs[0];
    for M := 0 to High(Marks) do
      if FlagIn(Sample, Marks[M]) then
        Run.Put(Marks[M], True);
    if Color <> '' then
      Run.Put('color', Color);
  end;
end;

{ Tables }

procedure CheckTableSize(Rows, Columns: Double);
begin
  if (Rows < 1) or (Rows > MaxBoardTableRows) then
    raise EBoardError.Create('invalid_argument', 'table rows must be in 1..=100');
  if (Columns < 1) or (Columns > MaxBoardTableColumns) then
    raise EBoardError.Create('invalid_argument', 'table cols must be in 1..=50');
end;

function NewTableProps(Rows, Columns: Integer; HeaderRow: Boolean): TJson;
var
  I: Integer;
  List: TJson;
begin
  CheckTableSize(Rows, Columns);
  Result := TJson.CreateObject;
  List := TJson.CreateArray;
  Result.Put('rowIds', List);
  for I := 1 to Rows do
    List.Add(TJson.CreateString('r' + IntToStr(I)));
  List := TJson.CreateArray;
  Result.Put('colIds', List);
  for I := 1 to Columns do
    List.Add(TJson.CreateString('c' + IntToStr(I)));
  Result.Put('headerRow', HeaderRow);
  Result.Put('cells', TJson.CreateObject);
end;

procedure ResizeIds(Table: TJson; const Key: string; Count: Integer; Prefix: Char);
var
  Ids, Cells, Widths: TJson;
  I, J, N, Colon: Integer;
  Name, Part: string;
  Used, IsRow: Boolean;
begin
  Ids := Table.Find(Key);
  IsRow := Prefix = 'r';
  Widths := nil;
  if not IsRow and IsList(Table.Find('colWidths')) then
    Widths := Table.Find('colWidths');
  while Ids.Count < Count do
  begin
    N := Ids.Count + 1;
    repeat
      Name := Prefix + IntToStr(N);
      Used := False;
      for I := 0 to Ids.Count - 1 do
        if TextOf(Ids[I]) = Name then
          Used := True;
      Inc(N);
    until not Used;
    Ids.Add(TJson.CreateString(Name));
    if Widths <> nil then
      Widths.Add(TJson.CreateNumber(160));
  end;
  Cells := Table.Find('cells');
  for I := Ids.Count - 1 downto Count do
  begin
    Name := TextOf(Ids[I]);
    Ids.Delete(I);
    if (Widths <> nil) and (I < Widths.Count) then
      Widths.Delete(I);
    if IsRecord(Cells) then
      for J := Cells.Count - 1 downto 0 do
      begin
        Part := Cells.Keys[J];
        Colon := Pos(':', Part);
        if IsRow then
        begin
          if Colon > 0 then
            Part := Copy(Part, 1, Colon - 1);
        end
        else if Colon > 0 then
          Part := Copy(Part, Colon + 1, MaxInt)
        else
          Part := '';
        if Part = Name then
          Cells.Remove(Cells.Keys[J]);
      end;
  end;
end;

function CellKey(Table: TJson; Row, Column: Integer): string;
var
  Rows, Columns: TJson;
begin
  Rows := Member(Table, 'rowIds');
  Columns := Member(Table, 'colIds');
  if not IsList(Rows) or not IsList(Columns) or (Row < 0) or (Column < 0) or
    (Row >= Rows.Count) or (Column >= Columns.Count) then
    raise EBoardError.Create('invalid_argument', 'cell index out of range');
  Result := TextOf(Rows[Row]) + ':' + TextOf(Columns[Column]);
end;

function CellText(Table: TJson; Row, Column: Integer): string;
begin
  Result := RichToPlain(Member(Member(Table, 'cells'), CellKey(Table, Row, Column)));
end;

function PatchedTable(Table, Patch: TJson): TJson;
var
  I: Integer;
  Value, Cells, Item: TJson;
  Key: string;
begin
  Result := Table.Clone;
  try
    if not IsRecord(Result.Find('cells')) then
      Result.Put('cells', TJson.CreateObject);
    Value := Member(Patch, 'rows');
    if IsNumber(Value) then
    begin
      CheckTableSize(Value.AsNumber, 1);
      ResizeIds(Result, 'rowIds', Trunc(Value.AsNumber), 'r');
    end;
    Value := Member(Patch, 'cols');
    if IsNumber(Value) then
    begin
      CheckTableSize(1, Value.AsNumber);
      ResizeIds(Result, 'colIds', Trunc(Value.AsNumber), 'c');
    end;
    Value := Member(Patch, 'headerRow');
    if (Value <> nil) and (Value.Kind = jkBoolean) then
      Result.Put('headerRow', Value.AsBoolean);
    Value := Member(Patch, 'fontSize');
    if IsNumber(Value) then
    begin
      if (Value.AsNumber <= 0) or (Value.AsNumber > 200) then
        raise EBoardError.Create('invalid_argument', 'table fontSize must be in (0, 200]');
      Result.Put('fontSize', Value.AsNumber);
    end;
    Value := Member(Patch, 'cells');
    if IsList(Value) then
    begin
      Cells := Result.Find('cells');
      for I := 0 to Value.Count - 1 do
      begin
        Item := Value[I];
        if not IsNumber(Member(Item, 'row')) or not IsNumber(Member(Item, 'col')) or
          not IsText(Member(Item, 'text')) then
          raise EBoardError.Create('invalid_argument', 'invalid tablePatch');
        Key := CellKey(Result, Trunc(NumberOf(Item, 'row')), Trunc(NumberOf(Item, 'col')));
        if TextIn(Item, 'text') = '' then
          Cells.Remove(Key)
        else
          Cells.Put(Key, PlainToRich(TextIn(Item, 'text')));
      end;
    end;
  except
    Result.Free;
    raise;
  end;
end;

{ The document }

function FormatSize(const Format: string; out Width, Height: Double): Boolean;
begin
  Result := True;
  Width := 1920;
  Height := 1080;
  if Format = 'a4_portrait' then
  begin
    Width := 1123;
    Height := 1587;
  end
  else if Format = 'a4_landscape' then
  begin
    Width := 1587;
    Height := 1123;
  end
  else
    Result := (Format = 'freeform') or (Format = 'wide_16_9') or (Format = 'custom');
end;

function NewBoard(const Id, PageId, Title: string): TJson;
var
  Pages, Page, Ground: TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('schemaVersion', BoardSchemaVersion);
  Result.Put('id', Id);
  Result.Put('title', Title);
  Pages := TJson.CreateArray;
  Result.Put('pages', Pages);
  Page := Pages.Add(TJson.CreateObject);
  Page.Put('id', PageId);
  Page.Put('title', '');
  Page.Put('orderKey', 'V');
  Page.Put('format', 'freeform');
  Page.Put('width', BoardFreeWidth);
  Page.Put('height', BoardFreeHeight);
  Ground := TJson.CreateObject;
  Ground.Put('kind', 'solid');
  Ground.Put('color', BoardPaperColor);
  Page.Put('background', Ground);
  Result.Put('objects', TJson.CreateArray);
  Result.Put('resources', TJson.CreateObject);
end;

procedure Refuse(const Message: string);
begin
  raise EBoardError.Create('invalid_schema', Message);
end;

function HasNumbers(Item: TJson; const Keys: array of string): Boolean;
var
  I: Integer;
begin
  Result := True;
  for I := 0 to High(Keys) do
    if not IsNumber(Item.Find(Keys[I])) then
      Exit(False);
end;

function HasTexts(Item: TJson; const Keys: array of string): Boolean;
var
  I: Integer;
begin
  Result := True;
  for I := 0 to High(Keys) do
    if not IsText(Item.Find(Keys[I])) then
      Exit(False);
end;

function IsLineStyle(Value: TJson): Boolean;
begin
  Result := IsOneOf(Value, ['solid', 'dashed', 'dotted']);
end;

function IsEnd(Value: TJson): Boolean;
begin
  if not IsRecord(Value) then
    Exit(False);
  if IsText(Value.Find('objectId')) then
    Result := IsOptional(Value.Find('anchorX'), jkNumber) and
      IsOptional(Value.Find('anchorY'), jkNumber)
  else
    Result := HasNumbers(Value, ['x', 'y']);
end;

function IsOptionalOf(Value: TJson; const Names: array of string): Boolean;
begin
  Result := (Value = nil) or IsOneOf(Value, Names);
end;

function PropsAreSound(const Kind: string; P, Resources: TJson; out Why: string): Boolean;
const
  Heads: array[0..3] of string = ('none', 'arrow', 'triangle', 'circle');
var
  I, J: Integer;
  List: TJson;

  function TextIsSound(const Key: string): Boolean;
  begin
    Result := (P.Find(Key) = nil) or IsRichText(P.Find(Key));
  end;

  function LooksAreSound: Boolean;
  begin
    Result := IsOptional(P.Find('fontSize'), jkNumber) and IsAlign(P.Find('align'));
  end;

begin
  Why := Kind + ' props';
  Result := False;
  if not IsRecord(P) then
    Exit;
  if Kind = 'sticky' then
    Result := HasTexts(P, ['color']) and TextIsSound('text') and LooksAreSound
  else if Kind = 'text' then
    Result := TextIsSound('text') and LooksAreSound and IsOptional(P.Find('color'), jkString) and
      IsOptional(P.Find('background'), jkString) and IsOptional(P.Find('borderColor'), jkString)
  else if Kind = 'shape' then
  begin
    Result := IsOneOf(P.Find('shape'), ['rectangle', 'rounded_rectangle', 'ellipse', 'triangle',
      'diamond', 'star', 'speech_bubble', 'block_arrow']) and HasTexts(P, ['fill', 'stroke']) and
      HasNumbers(P, ['strokeWidth']) and TextIsSound('text') and LooksAreSound and
      ((P.Find('lineStyle') = nil) or (P.Find('lineStyle').Kind = jkNull) or
      IsLineStyle(P.Find('lineStyle')));
    if Result and (NumberOf(P, 'strokeWidth') < 0) then
    begin
      Why := 'invalid strokeWidth';
      Result := False;
    end;
  end
  else if Kind = 'connector' then
  begin
    Result := IsEnd(P.Find('start')) and IsEnd(P.Find('end')) and HasTexts(P, ['color']) and
      HasNumbers(P, ['strokeWidth']) and
      IsOptionalOf(P.Find('routing'), ['straight', 'elbow', 'curved']) and
      IsOptionalOf(P.Find('startHead'), Heads) and IsOptionalOf(P.Find('endHead'), Heads) and
      IsOptionalOf(P.Find('lineStyle'), ['solid', 'dashed', 'dotted']) and
      ((P.Find('label') = nil) or (P.Find('label').Kind = jkNull) or IsRichText(P.Find('label')))
      and IsOptional(P.Find('waypoints'), jkArray);
    List := P.Find('waypoints');
    if Result and IsList(List) then
      for I := 0 to List.Count - 1 do
        if not IsRecord(List[I]) or not HasNumbers(List[I], ['x', 'y']) then
          Exit(False);
    if Result and (NumberOf(P, 'strokeWidth') < 0) then
    begin
      Why := 'invalid strokeWidth';
      Result := False;
    end;
  end
  else if Kind = 'stroke' then
  begin
    List := P.Find('points');
    if not IsOneOf(P.Find('tool'), ['pen', 'highlighter']) or not HasTexts(P, ['color']) or
      not HasNumbers(P, ['width']) or not IsList(List) or
      not ((P.Find('opacity') = nil) or IsNumber(P.Find('opacity'))) then
      Exit;
    for I := 0 to List.Count - 1 do
    begin
      if not IsList(List[I]) or (List[I].Count <> 3) then
        Exit;
      for J := 0 to 2 do
        if not IsNumber(List[I][J]) then
          Exit;
    end;
    if (NumberOf(P, 'width') <= 0) or not InRange(NumberOf(P, 'opacity', 1), 0, 1) then
      Why := 'invalid stroke metrics'
    else if List.Count = 0 then
      Why := 'stroke has no points'
    else
      Result := True;
  end
  else if Kind = 'image' then
  begin
    if not HasTexts(P, ['resourceId']) or not IsOptional(P.Find('alt'), jkString) then
      Exit;
    Result := Member(Resources, TextIn(P, 'resourceId')) <> nil;
    if not Result then
      Why := 'references missing resource ' + TextIn(P, 'resourceId');
  end
  else if Kind = 'table' then
  begin
    if not IsList(P.Find('rowIds')) or not IsList(P.Find('colIds')) or
      not IsOptional(P.Find('fontSize'), jkNumber) or
      not ((P.Find('headerRow') = nil) or (P.Find('headerRow').Kind = jkBoolean)) then
      Exit;
    List := P.Find('cells');
    if List <> nil then
    begin
      if not IsRecord(List) then
        Exit;
      for I := 0 to List.Count - 1 do
        if not IsRichText(List[I]) then
          Exit;
    end;
    Result := (P.Find('rowIds').Count > 0) and (P.Find('colIds').Count > 0);
    if not Result then
      Why := 'table must have >=1 row and col';
  end
  else if Kind = 'sticker' then
    Result := HasTexts(P, ['stickerId']) and (Trim(TextIn(P, 'stickerId')) <> '') and
      IsOptional(P.Find('tint'), jkString)
  else if Kind = 'link' then
  begin
    if not HasTexts(P, ['url', 'title']) or not IsOptional(P.Find('description'), jkString) or
      not IsOptional(P.Find('previewResourceId'), jkString) then
      Exit;
    if Trim(TextIn(P, 'url')) = '' then
      Why := 'link url must not be empty'
    else if IsText(P.Find('previewResourceId')) and
      (Member(Resources, TextIn(P, 'previewResourceId')) = nil) then
      Why := 'references missing previewResourceId'
    else
      Result := True;
  end
  else
    Why := 'unknown kind ' + Kind;
end;

procedure CheckShape(Doc: TJson);
var
  I: Integer;
  List, Item: TJson;

  procedure Bad(const What: string);
  begin
    raise EBoardError.Create('invalid_json', 'board.json parse error: ' + What);
  end;

begin
  if not IsRecord(Doc) then
    Bad('no object');
  if not IsNumber(Doc.Find('schemaVersion')) then
    Bad('schemaVersion');
  if not IsText(Doc.Find('id')) then
    Bad('id');
  if (Doc.Find('title') <> nil) and not IsText(Doc.Find('title')) then
    Bad('title');
  if not IsList(Doc.Find('pages')) then
    Bad('pages');
  if (Doc.Find('objects') <> nil) and not IsList(Doc.Find('objects')) then
    Bad('objects');
  List := Doc.Find('pages');
  for I := 0 to List.Count - 1 do
  begin
    Item := List[I];
    if not IsRecord(Item) or not HasTexts(Item, ['id', 'orderKey', 'format']) or
      not HasNumbers(Item, ['width', 'height']) or not IsRecord(Item.Find('background')) then
      Bad('page');
    if not IsOneOf(Item.Find('format'), ['freeform', 'wide_16_9', 'a4_portrait', 'a4_landscape',
      'custom']) then
      Bad('page format');
    Item := Item.Find('background');
    if TextIn(Item, 'kind') = 'solid' then
    begin
      if not HasTexts(Item, ['color']) then
        Bad('background');
    end
    else if TextIn(Item, 'kind') = 'grid' then
    begin
      if not HasTexts(Item, ['color']) or not IsOneOf(Item.Find('pattern'), ['dot', 'line']) then
        Bad('background');
    end
    else if TextIn(Item, 'kind') = 'image' then
    begin
      if not HasTexts(Item, ['resourceId']) or not HasNumbers(Item, ['width', 'height']) then
        Bad('background');
    end
    else
      Bad('background');
  end;
  List := Doc.Find('objects');
  if List <> nil then
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      if not IsRecord(Item) or not HasTexts(Item, ['id', 'pageId', 'kind', 'orderKey']) or
        not HasNumbers(Item, ['x', 'y', 'width', 'height']) or (Item.Find('props') = nil) or
        not ((Item.Find('rotation') = nil) or IsNumber(Item.Find('rotation'))) or
        not IsOptional(Item.Find('groupId'), jkString) then
        Bad('object');
      if not IsOneOf(Item.Find('kind'), ['sticky', 'text', 'shape', 'connector', 'stroke', 'image',
        'table', 'sticker', 'link']) then
        Bad('object kind');
    end;
  List := Doc.Find('resources');
  if List <> nil then
  begin
    if not IsRecord(List) then
      Bad('resources');
    for I := 0 to List.Count - 1 do
      if not IsRecord(List[I]) or not HasTexts(List[I], ['path', 'mime']) or
        not HasNumbers(List[I], ['width', 'height', 'byteLength']) or
        not IsOneOf(List[I].Find('mime'), ['image/png', 'image/jpeg', 'image/gif', 'image/webp'])
        then
        Bad('resource');
  end;
end;

procedure ValidateBoard(Doc: TJson);
var
  I: Integer;
  Ids: TStringList;
  List, Resources, Item, Ground, PageIds: TJson;
  Id, Why: string;
begin
  CheckShape(Doc);
  if NumberOf(Doc, 'schemaVersion') <> BoardSchemaVersion then
    raise EBoardError.Create('unsupported_schema_version', 'unsupported schemaVersion ' +
      Doc.Find('schemaVersion').ToText);
  if Trim(TextIn(Doc, 'id')) = '' then
    Refuse('board id must not be empty');
  List := BoardPages(Doc);
  if List.Count = 0 then
    Refuse('board must have at least one page');
  Resources := Doc.Find('resources');
  PageIds := nil;
  Ids := TStringList.Create;
  try
    Ids.CaseSensitive := True;
    Ids.Sorted := True;
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      Id := TextIn(Item, 'id');
      if (Trim(Id) = '') or (Ids.IndexOf(Id) >= 0) then
        Refuse('duplicate or empty page id ''' + Id + '''');
      Ids.Add(Id);
      if not IsOrderKey(TextIn(Item, 'orderKey')) then
        Refuse('invalid page orderKey ''' + TextIn(Item, 'orderKey') + '''');
      if (NumberOf(Item, 'width') <= 0) or (NumberOf(Item, 'height') <= 0) then
        Refuse('page ''' + Id + ''' dimensions must be positive finite numbers');
      Ground := Item.Find('background');
      if TextIn(Ground, 'kind') = 'image' then
      begin
        if Member(Resources, TextIn(Ground, 'resourceId')) = nil then
          Refuse('page ''' + Id + ''' background references missing resource');
        if (NumberOf(Ground, 'width') <= 0) or (NumberOf(Ground, 'height') <= 0) then
          Refuse('page ''' + Id + ''' background image dimensions must be positive');
      end;
    end;
    List := BoardObjects(Doc);
    if List = nil then
      Exit;
    PageIds := TJson.CreateObject;
    for I := 0 to Ids.Count - 1 do
      PageIds.Put(Ids[I], True);
    Ids.Clear;
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      Id := TextIn(Item, 'id');
      if (Trim(Id) = '') or (Ids.IndexOf(Id) >= 0) then
        Refuse('duplicate or empty object id ''' + Id + '''');
      Ids.Add(Id);
      if PageIds.Find(TextIn(Item, 'pageId')) = nil then
        Refuse('object ''' + Id + ''' references unknown pageId');
      if not IsOrderKey(TextIn(Item, 'orderKey')) then
        Refuse('object ''' + Id + ''' invalid orderKey');
      if (TextIn(Item, 'kind') <> 'connector') and
        ((NumberOf(Item, 'width') <= 0) or (NumberOf(Item, 'height') <= 0)) then
        Refuse('object ''' + Id + ''' width and height must be > 0');
      if not PropsAreSound(TextIn(Item, 'kind'), Item.Find('props'), Resources, Why) then
        Refuse('object ' + Id + ' ' + Why);
    end;
  finally
    PageIds.Free;
    Ids.Free;
  end;
end;

{ Known gives the fields that come first. What Item has beside them follows as it is. }
function Ordered(Item: TJson; const Known: array of string): TJson;
var
  I: Integer;
begin
  Result := TJson.CreateObject;
  for I := 0 to High(Known) do
    if Item.Find(Known[I]) <> nil then
      Result.Put(Known[I], Item.Find(Known[I]).Clone);
  for I := 0 to Item.Count - 1 do
    if Result.Find(Item.Keys[I]) = nil then
      Result.Put(Item.Keys[I], Item[I].Clone);
end;

function SortedKeys(Item: TJson): TJson;
var
  I: Integer;
  Names: TStringList;
begin
  Result := TJson.CreateObject;
  if not IsRecord(Item) then
    Exit;
  Names := TStringList.Create;
  try
    Names.CaseSensitive := True;
    Names.UseLocale := False;
    for I := 0 to Item.Count - 1 do
      Names.Add(Item.Keys[I]);
    Names.Sort;
    for I := 0 to Names.Count - 1 do
      Result.Put(Names[I], Item.Find(Names[I]).Clone);
  finally
    Names.Free;
  end;
end;

function CanonicalBoard(Doc: TJson): TJson;
var
  I: Integer;
  List, Item, Made: TJson;
begin
  Result := Ordered(Doc, ['schemaVersion', 'id', 'title', 'pages', 'objects', 'resources']);
  if Result.Find('title') = nil then
    Result.Put('title', '');
  List := TJson.CreateArray;
  for I := 0 to BoardPages(Doc).Count - 1 do
  begin
    Item := BoardPages(Doc)[I];
    Made := Ordered(Item, ['id', 'title', 'orderKey', 'format', 'width', 'height', 'background']);
    if Made.Find('title') = nil then
      Made.Put('title', '');
    List.Add(Made);
  end;
  Result.Put('pages', List);
  List := TJson.CreateArray;
  if BoardObjects(Doc) <> nil then
    for I := 0 to BoardObjects(Doc).Count - 1 do
    begin
      Item := BoardObjects(Doc)[I];
      Made := Ordered(Item, ['id', 'pageId', 'kind', 'orderKey', 'x', 'y', 'width', 'height',
        'rotation', 'groupId', 'props']);
      if Made.Find('rotation') = nil then
        Made.Put('rotation', 0);
      if (Made.Find('groupId') <> nil) and (Made.Find('groupId').Kind = jkNull) then
        Made.Remove('groupId');
      List.Add(Made);
    end;
  Result.Put('objects', List);
  Result.Put('resources', SortedKeys(Doc.Find('resources')));
end;

function PrettyJson(Value: TJson): string;
var
  Text: TStringBuilder;

  procedure Put(Item: TJson; Depth: Integer);
  var
    I: Integer;
    Inner: string;
  begin
    if not (Item.Kind in [jkArray, jkObject]) or (Item.Count = 0) then
    begin
      Text.Append(Item.ToText);
      Exit;
    end;
    Inner := StringOfChar(' ', Depth * 2 + 2);
    if Item.Kind = jkArray then
      Text.Append('[')
    else
      Text.Append('{');
    for I := 0 to Item.Count - 1 do
    begin
      if I > 0 then
        Text.Append(',');
      Text.Append(#10).Append(Inner);
      if Item.Kind = jkObject then
        Text.Append(QuoteJson(Item.Keys[I])).Append(': ');
      Put(Item[I], Depth + 1);
    end;
    Text.Append(#10).Append(StringOfChar(' ', Depth * 2));
    if Item.Kind = jkArray then
      Text.Append(']')
    else
      Text.Append('}');
  end;

begin
  Text := TStringBuilder.Create;
  try
    Put(Value, 0);
    Result := Text.ToString;
  finally
    Text.Free;
  end;
end;

{ Reading }

function NumberOf(Value: TJson; const Key: string; Default: Double): Double;
var
  Found: TJson;
begin
  Found := Member(Value, Key);
  if IsNumber(Found) then
    Result := Found.AsNumber
  else
    Result := Default;
end;

function TextIn(Value: TJson; const Key, Default: string): string;
begin
  Result := TextOf(Member(Value, Key), Default);
end;

function FlagIn(Value: TJson; const Key: string): Boolean;
var
  Found: TJson;
begin
  Found := Member(Value, Key);
  Result := (Found <> nil) and (Found.Kind = jkBoolean) and Found.AsBoolean;
end;

function BoardPages(Doc: TJson): TJson;
begin
  Result := Member(Doc, 'pages');
end;

function BoardObjects(Doc: TJson): TJson;
begin
  Result := Member(Doc, 'objects');
end;

function IndexById(List: TJson; const Id: string): Integer;
begin
  if List <> nil then
    for Result := 0 to List.Count - 1 do
      if TextIn(List[Result], 'id') = Id then
        Exit;
  Result := -1;
end;

function FindById(List: TJson; const Id: string): TJson;
var
  Index: Integer;
begin
  Index := IndexById(List, Id);
  if Index < 0 then
    Result := nil
  else
    Result := List[Index];
end;

function FindPage(Doc: TJson; const Id: string): TJson;
begin
  Result := FindById(BoardPages(Doc), Id);
end;

function FindObject(Doc: TJson; const Id: string): TJson;
begin
  Result := FindById(BoardObjects(Doc), Id);
end;

function PageObjects(Doc: TJson; const PageId: string): TList;
var
  I, At: Integer;
  List: TJson;
  Key: string;
begin
  Result := TList.Create;
  List := BoardObjects(Doc);
  if List = nil then
    Exit;
  for I := 0 to List.Count - 1 do
    if TextIn(List[I], 'pageId') = PageId then
    begin
      Key := TextIn(List[I], 'orderKey');
      At := Result.Count;
      while (At > 0) and (CompareStr(TextIn(TJson(Result[At - 1]), 'orderKey'), Key) > 0) do
        Dec(At);
      Result.Insert(At, List[I]);
    end;
end;

function FrameOf(Item: TJson): TBoardRect;
begin
  Result := BoardRect(NumberOf(Item, 'x'), NumberOf(Item, 'y'), NumberOf(Item, 'width'),
    NumberOf(Item, 'height'));
end;

function EndPoint(Doc, AnEnd: TJson; out Point: TBoardPoint): Boolean;
var
  Target: TJson;
  Frame: TBoardRect;
begin
  Point := BoardPoint(0, 0);
  if IsText(Member(AnEnd, 'objectId')) then
  begin
    Target := FindObject(Doc, TextIn(AnEnd, 'objectId'));
    Result := Target <> nil;
    if not Result then
      Exit;
    Frame := FrameOf(Target);
    Point := BoardPoint(Frame.X + Frame.W * NumberOf(AnEnd, 'anchorX', 0.5),
      Frame.Y + Frame.H * NumberOf(AnEnd, 'anchorY', 0.5));
  end
  else
  begin
    Result := True;
    Point := BoardPoint(NumberOf(AnEnd, 'x'), NumberOf(AnEnd, 'y'));
  end;
end;

function RotatedBounds(const Frame: TBoardRect; Degrees: Double): TBoardRect;
var
  I: Integer;
  S, C, DX, DY, X, Y, X1, Y1, X2, Y2: Double;
begin
  if Abs(Degrees) < 1e-9 then
    Exit(Frame);
  SinCos(DegToRad(Degrees), S, C);
  X1 := Infinity;
  Y1 := Infinity;
  X2 := NegInfinity;
  Y2 := NegInfinity;
  for I := 0 to 3 do
  begin
    DX := Frame.W / 2;
    DY := Frame.H / 2;
    if I in [0, 3] then
      DX := -DX;
    if I in [0, 1] then
      DY := -DY;
    X := Frame.X + Frame.W / 2 + DX * C - DY * S;
    Y := Frame.Y + Frame.H / 2 + DX * S + DY * C;
    X1 := Min(X1, X);
    Y1 := Min(Y1, Y);
    X2 := Max(X2, X);
    Y2 := Max(Y2, Y);
  end;
  Result := BoardRect(X1, Y1, X2 - X1, Y2 - Y1);
end;

function ExtentOf(Doc, Item: TJson): TBoardRect;
var
  I: Integer;
  Props, List: TJson;
  Points: TStrokePoints;
  Kind: string;
  Pad, X1, Y1, X2, Y2: Double;
  Point: TBoardPoint;
  Any: Boolean;

  procedure Take(X, Y: Double);
  begin
    X1 := Min(X1, X - Pad);
    Y1 := Min(Y1, Y - Pad);
    X2 := Max(X2, X + Pad);
    Y2 := Max(Y2, Y + Pad);
    Any := True;
  end;

begin
  Kind := TextIn(Item, 'kind');
  Props := Item.Find('props');
  Any := False;
  X1 := Infinity;
  Y1 := Infinity;
  X2 := NegInfinity;
  Y2 := NegInfinity;
  if Kind = 'stroke' then
  begin
    Pad := Max(NumberOf(Props, 'width', 1), 1) / 2;
    Points := StrokePoints(Props);
    for I := 0 to High(Points) do
      Take(NumberOf(Item, 'x') + Points[I].X, NumberOf(Item, 'y') + Points[I].Y);
  end
  else if Kind = 'connector' then
  begin
    Pad := Max(Max(NumberOf(Props, 'strokeWidth', 2), 2) * 2, 8);
    if EndPoint(Doc, Props.Find('start'), Point) then
      Take(Point.X, Point.Y);
    if EndPoint(Doc, Props.Find('end'), Point) then
      Take(Point.X, Point.Y);
    List := Props.Find('waypoints');
    if IsList(List) then
      for I := 0 to List.Count - 1 do
        Take(NumberOf(List[I], 'x'), NumberOf(List[I], 'y'));
  end;
  if Any then
    Result := BoardRect(X1, Y1, X2 - X1, Y2 - Y1)
  else
    Result := RotatedBounds(FrameOf(Item), NumberOf(Item, 'rotation'));
end;

function PageBounds(Doc: TJson; const PageId: string; Margin: Double): TBoardRect;
var
  I: Integer;
  Page, List: TJson;
  Any: Boolean;
begin
  Page := FindPage(Doc, PageId);
  Result := BoardRect(0, 0, NumberOf(Page, 'width', BoardFreeWidth),
    NumberOf(Page, 'height', BoardFreeHeight));
  List := BoardObjects(Doc);
  if (Page = nil) or (TextIn(Page, 'format') <> 'freeform') or (List = nil) then
    Exit;
  Any := False;
  for I := 0 to List.Count - 1 do
    if TextIn(List[I], 'pageId') = PageId then
    begin
      if Any then
        Result := UnionRect(Result, ExtentOf(Doc, List[I]))
      else
        Result := ExtentOf(Doc, List[I]);
      Any := True;
    end;
  if Any then
  begin
    Margin := Max(Margin, 0);
    Result := BoardRect(Result.X - Margin, Result.Y - Margin, Max(Result.W + 2 * Margin, 1),
      Max(Result.H + 2 * Margin, 1));
  end;
end;

function StrokePoints(Props: TJson): TStrokePoints;
var
  I: Integer;
  List: TJson;
begin
  Result := nil;
  List := Member(Props, 'points');
  if not IsList(List) then
    Exit;
  SetLength(Result, List.Count);
  for I := 0 to List.Count - 1 do
    if IsList(List[I]) and (List[I].Count >= 2) then
    begin
      Result[I].X := List[I][0].AsNumber;
      Result[I].Y := List[I][1].AsNumber;
      Result[I].Pressure := 0.5;
      if List[I].Count > 2 then
        Result[I].Pressure := List[I][2].AsNumber;
    end;
end;

{ Pictures }

function ReadImageHeader(const Data: TBytes; out Header: TImageHeader): Boolean;

  function Byte2(At: Integer; Little: Boolean): Integer;
  begin
    if (At < 0) or (At + 1 > High(Data)) then
      Exit(-1);
    if Little then
      Result := Data[At] or (Data[At + 1] shl 8)
    else
      Result := (Data[At] shl 8) or Data[At + 1];
  end;

  function Byte4(At: Integer; Little: Boolean): Int64;
  begin
    if (At < 0) or (At + 3 > High(Data)) then
      Exit(-1);
    if Little then
      Result := Int64(Byte2(At, True)) or (Int64(Byte2(At + 2, True)) shl 16)
    else
      Result := (Int64(Byte2(At, False)) shl 16) or Byte2(At + 2, False);
  end;

  function Mark(At: Integer; const Text: RawByteString): Boolean;
  begin
    Result := (At + Length(Text) <= Length(Data)) and
      CompareMem(@Data[At], @Text[1], Length(Text));
  end;

  function Take(const Mime: string; Width, Height: Int64): Boolean;
  begin
    Result := InRange(Width, 1, MaxBoardImageSide) and InRange(Height, 1, MaxBoardImageSide);
    if not Result then
      Exit;
    Header.Mime := Mime;
    Header.Width := Width;
    Header.Height := Height;
  end;

  function Orientation(At, Size: Integer): Integer;
  var
    Little: Boolean;
    Tiff, Table, I: Integer;
  begin
    Result := 0;
    if (Size < 14) or not Mark(At, 'Exif'#0#0) then
      Exit;
    Tiff := At + 6;
    Little := Mark(Tiff, 'II');
    if not Little and not Mark(Tiff, 'MM') then
      Exit;
    if Byte2(Tiff + 2, Little) <> 42 then
      Exit;
    Table := Tiff + Byte4(Tiff + 4, Little);
    for I := 0 to Byte2(Table, Little) - 1 do
    begin
      if Table + 14 + I * 12 > At + Size then
        Break;
      if Byte2(Table + 2 + I * 12, Little) = $112 then
        Exit(Byte2(Table + 10 + I * 12, Little));
    end;
  end;

  function Jpeg: Boolean;
  var
    At, Size, Turned, Found: Integer;
    Code: Byte;
  begin
    Result := False;
    At := 2;
    Turned := 1;
    while At + 4 <= Length(Data) do
    begin
      while (At < Length(Data)) and (Data[At] <> $FF) do
        Inc(At);
      while (At < Length(Data)) and (Data[At] = $FF) do
        Inc(At);
      if At >= Length(Data) then
        Exit;
      Code := Data[At];
      Inc(At);
      if Code in [$D9, $DA] then
        Exit;
      if (Code in [$D0..$D8]) or (Code = 1) then
        Continue;
      Size := Byte2(At, False);
      if (Size < 2) or (At + Size > Length(Data)) then
        Exit;
      if Code = $E1 then
      begin
        Found := Orientation(At + 2, Size - 2);
        if Found > 0 then
          Turned := Found;
      end
      else if (Code in [$C0..$CF]) and not (Code in [$C4, $C8, $CC]) then
      begin
        if Size < 7 then
          Exit;
        if Turned in [5..8] then
          Exit(Take('image/jpeg', Byte2(At + 3, False), Byte2(At + 5, False)));
        Exit(Take('image/jpeg', Byte2(At + 5, False), Byte2(At + 3, False)));
      end;
      Inc(At, Size);
    end;
  end;

begin
  Header := Default(TImageHeader);
  Result := False;
  if (Length(Data) >= 24) and Mark(0, #$89'PNG'#13#10#$1A#10) and Mark(12, 'IHDR') then
    Result := Take('image/png', Byte4(16, False), Byte4(20, False))
  else if (Length(Data) >= 4) and (Data[0] = $FF) and (Data[1] = $D8) then
    Result := Jpeg
  else if (Length(Data) >= 10) and (Mark(0, 'GIF87a') or Mark(0, 'GIF89a')) then
    Result := Take('image/gif', Byte2(6, True), Byte2(8, True))
  else if (Length(Data) >= 30) and Mark(0, 'RIFF') and Mark(8, 'WEBP') then
  begin
    if Mark(12, 'VP8X') then
      Result := Take('image/webp', 1 + Byte2(24, True) + Data[26] shl 16,
        1 + Byte2(27, True) + Data[29] shl 16)
    else if Mark(12, 'VP8 ') then
      Result := (Data[23] = $9D) and (Data[24] = 1) and (Data[25] = $2A) and
        Take('image/webp', Byte2(26, True) and $3FFF, Byte2(28, True) and $3FFF)
    else if Mark(12, 'VP8L') then
      Result := (Data[20] = $2F) and Take('image/webp', (Byte4(21, True) and $3FFF) + 1,
        ((Byte4(21, True) shr 14) and $3FFF) + 1);
  end;
end;

end.
