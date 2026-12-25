{ Changes of a whiteboard: the list of steps that the editor makes, and later the AI, and boards made
  from a template. From placement.rs, edit_plan.rs and template.rs of packages/whiteboard-engine. }
unit Office.Board.Edit;

{$mode delphi}{$H+}

interface

uses
  Classes, SysUtils, Math, Office.Json, Office.Board.Model;

type
  TBatchMode = (bmAllOrNothing, bmBestEffort, bmStopOnError);

  TBoardStep = record
    Op: string;
    { What was made, what was changed, and the code and the text of what went wrong }
    Created, Target, Code, Message: string;
  end;

  TBoardPlan = record
    Ok, Changed: Boolean;
    { Belongs to the caller, and is always there }
    Doc: TJson;
    Steps: array of TBoardStep;
  end;

{ Carries out a list of steps on a copy. With bmAllOrNothing the copy is as the board was when one
  of them fails. }
function PlanBoardEdit(Doc, Steps: TJson; const DefaultPage: string;
  Mode: TBatchMode = bmAllOrNothing): TBoardPlan;

{ A copy with the pages of the template, or with its blocks on the page that is shown. Raises
  EBoardError. NewPage is the first page that was added, if there is one. }
function BoardWithTemplate(Doc, Template: TJson; const ActivePage: string;
  out NewPage: string): TJson;

{ The first place where nothing lies }
function FreePlace(Doc, Page: TJson; Width, Height: Double; Gap: Double = 24): TBoardPoint;

implementation

const
  MaxTemplateDepth = 16;
  MaxTemplateBlocks = 2000;
  DefaultGap = 24;
  DefaultPadding = 48;
  Origin = 80;

type
  TIdSet = class(TStringList)
  public
    constructor Create(Doc: TJson);
    { False when it is taken }
    function Take(const Id: string): Boolean;
    function Next(const Prefix: string): string;
  end;

procedure Fail(const Code, Message: string);
begin
  raise EBoardError.Create(Code, Message);
end;

procedure Invalid(const Message: string);
begin
  Fail('invalid_argument', Message);
end;

constructor TIdSet.Create(Doc: TJson);
var
  I: Integer;
  List: TJson;
begin
  inherited Create;
  CaseSensitive := True;
  Sorted := True;
  List := BoardPages(Doc);
  for I := 0 to List.Count - 1 do
    Add(TextIn(List[I], 'id'));
  List := BoardObjects(Doc);
  for I := 0 to List.Count - 1 do
    Add(TextIn(List[I], 'id'));
end;

function TIdSet.Take(const Id: string): Boolean;
begin
  Result := (Id <> '') and (IndexOf(Id) < 0);
  if Result then
    Add(Id);
end;

function TIdSet.Next(const Prefix: string): string;
var
  N: Integer;
begin
  N := 0;
  repeat
    Inc(N);
    Result := Prefix + '-' + IntToStr(N);
  until Take(Result);
end;

{ Placement }

function Overlaps(const A, B: TBoardRect; Gap: Double): Boolean;
begin
  Result := (A.X < B.Right + Gap) and (A.Right + Gap > B.X) and (A.Y < B.Bottom + Gap) and
    (A.Bottom + Gap > B.Y);
end;

function TakenPlaces(Doc: TJson; const PageId: string): TBoardRects;
var
  I, Count: Integer;
  List: TJson;
begin
  List := BoardObjects(Doc);
  SetLength(Result, List.Count);
  Count := 0;
  for I := 0 to List.Count - 1 do
    if TextIn(List[I], 'pageId') = PageId then
    begin
      Result[Count] := FrameOf(List[I]);
      Result[Count].W := Max(Result[Count].W, 1);
      Result[Count].H := Max(Result[Count].H, 1);
      Inc(Count);
    end;
  SetLength(Result, Count);
end;

function IsFree(const Taken: TBoardRects; const Place: TBoardRect; Gap: Double): Boolean;
var
  I: Integer;
begin
  for I := 0 to High(Taken) do
    if Overlaps(Place, Taken[I], Gap / 2) then
      Exit(False);
  Result := True;
end;

function FreePlace(Doc, Page: TJson; Width, Height, Gap: Double): TBoardPoint;
var
  Taken: TBoardRects;
  X, Y, PageW, PageH, MaxX, MaxY: Double;
  I: Integer;
begin
  Taken := TakenPlaces(Doc, TextIn(Page, 'id'));
  if Gap <= 0 then
    Gap := DefaultGap;
  PageW := NumberOf(Page, 'width');
  PageH := NumberOf(Page, 'height');
  if TextIn(Page, 'format') <> 'freeform' then
  begin
    PageW := Max(PageW, Width + Origin * 2);
    PageH := Max(PageH, Height + Origin * 2);
  end;
  MaxX := Max(PageW - Origin - Width, Origin);
  MaxY := Max(PageH - Origin - Height, Origin);
  Y := Origin;
  while Y <= MaxY + 1e-6 do
  begin
    X := Origin;
    while X <= MaxX + 1e-6 do
    begin
      if IsFree(Taken, BoardRect(X, Y, Width, Height), Gap) then
        Exit(BoardPoint(X, Y));
      X := X + Max(Width + Gap, 40);
    end;
    Y := Y + Max(Height + Gap, 40);
  end;
  Y := Origin;
  for I := 0 to High(Taken) do
    Y := Max(Y, Taken[I].Bottom);
  Result := BoardPoint(Origin, Y + Gap);
end;

function NearPlace(Doc: TJson; const PageId, Side: string; const Anchor: TBoardRect; Width,
  Height, Gap: Double): TBoardPoint;
var
  Taken: TBoardRects;
  StepX, StepY: Double;
  I: Integer;
begin
  Taken := TakenPlaces(Doc, PageId);
  if Gap <= 0 then
    Gap := DefaultGap;
  StepX := 0;
  StepY := 0;
  Result := BoardPoint(Anchor.X, Anchor.Y);
  if Side = 'below' then
    Result.Y := Anchor.Bottom + Gap
  else if Side = 'above' then
    Result.Y := Anchor.Y - Height - Gap
  else if Side = 'left' then
    Result.X := Anchor.X - Width - Gap
  else
    Result.X := Anchor.Right + Gap;
  if (Side = 'below') or (Side = 'above') then
    StepX := Width + Gap
  else
    StepY := Height + Gap;
  for I := 1 to 40 do
  begin
    if IsFree(Taken, BoardRect(Result.X, Result.Y, Width, Height), Gap) then
      Exit;
    Result.X := Result.X + StepX;
    Result.Y := Result.Y + StepY;
  end;
end;

{ The steps }

function LastKey(Doc: TJson; const PageId: string; Except_: TJson = nil): string;
var
  I: Integer;
  List: TJson;
begin
  Result := '';
  List := BoardObjects(Doc);
  for I := 0 to List.Count - 1 do
    if (List[I] <> Except_) and (TextIn(List[I], 'pageId') = PageId) and
      (CompareStr(TextIn(List[I], 'orderKey'), Result) > 0) then
      Result := TextIn(List[I], 'orderKey');
end;

function FirstKey(Doc: TJson; const PageId: string; Except_: TJson): string;
var
  I: Integer;
  List: TJson;
  Key: string;
begin
  Result := '';
  List := BoardObjects(Doc);
  for I := 0 to List.Count - 1 do
    if (List[I] <> Except_) and (TextIn(List[I], 'pageId') = PageId) then
    begin
      Key := TextIn(List[I], 'orderKey');
      if (Result = '') or (CompareStr(Key, Result) < 0) then
        Result := Key;
    end;
end;

{ By its id, its title or its number from 1 }
function PageOf(Doc, Step: TJson; const DefaultPage: string): TJson;
var
  I: Integer;
  Name: string;
  List: TJson;
begin
  List := BoardPages(Doc);
  Name := TextIn(Step, 'pageId', DefaultPage);
  if Name = '' then
  begin
    if List.Count = 0 then
      Fail('page_not_found', 'board has no pages');
    Exit(List[0]);
  end;
  Result := FindById(List, Name);
  if Result <> nil then
    Exit;
  for I := 0 to List.Count - 1 do
    if (TextIn(List[I], 'title') <> '') and SameText(TextIn(List[I], 'title'), Name) then
      Exit(List[I]);
  I := StrToIntDef(Name, 0);
  if (I >= 1) and (I <= List.Count) then
    Exit(List[I - 1]);
  Fail('page_not_found', 'page ''' + Name + ''' not found');
end;

procedure DefaultSize(const Kind: string; out Width, Height: Double);
const
  Kinds: array[0..8] of string = ('sticky', 'text', 'shape', 'connector', 'stroke', 'image',
    'table', 'sticker', 'link');
  Sizes: array[0..8, 0..1] of Double = ((220, 180), (280, 64), (240, 140), (0, 0), (160, 80),
    (360, 240), (480, 220), (120, 120), (320, 120));
var
  I: Integer;
begin
  for I := 0 to High(Kinds) do
    if Kinds[I] = Kind then
    begin
      Width := Sizes[I, 0];
      Height := Sizes[I, 1];
      Exit;
    end;
  Invalid('invalid object kind: ' + Kind);
end;

function RichOf(Value: TJson): TJson;
begin
  if IsText(Value) then
    Exit(PlainToRich(Value.AsString));
  if not IsRichText(Value) then
    Invalid('invalid rich text value');
  Result := Value.Clone;
end;

function EndOf(Doc, Value: TJson): TJson;
begin
  if IsText(Value) then
  begin
    Result := TJson.CreateObject;
    Result.Put('objectId', Value.AsString);
  end
  else if IsRecord(Value) then
    Result := Value.Clone
  else
  begin
    Result := nil;
    Invalid('invalid connector end');
  end;
  if IsText(Result.Find('objectId')) and (FindObject(Doc, TextIn(Result, 'objectId')) = nil) then
  begin
    Result.Free;
    Fail('target_not_found', 'connector target object not found');
  end;
end;

function PropsFor(const Kind: string; Step, Doc: TJson): TJson;
var
  Given: TJson;

  function Field(const Key: string): TJson;
  begin
    Result := Member(Given, Key);
    if Result = nil then
      Result := Step.Find(Key);
  end;

  { One of the two names }
  function Either(const First, Second: string): TJson;
  begin
    Result := Field(First);
    if Result = nil then
      Result := Field(Second);
  end;

  procedure Words(const Key: string; const Default: string = '');
  var
    Value: TJson;
  begin
    Value := Field(Key);
    if IsText(Value) then
      Result.Put(Key, Value.AsString)
    else if Default <> '' then
      Result.Put(Key, Default);
  end;

  { Kept as it is, and looked at with the rest of the board }
  procedure Choice(const Key: string; const Default: string = '');
  var
    Value: TJson;
  begin
    Value := Field(Key);
    if Value <> nil then
      Result.Put(Key, Value.Clone)
    else if Default <> '' then
      Result.Put(Key, Default);
  end;

  procedure Amount(const Key: string);
  begin
    if IsNumber(Field(Key)) then
      Result.Put(Key, Field(Key).AsNumber);
  end;

  procedure Letters;
  begin
    if Field('text') = nil then
      Result.Put('text', PlainToRich(''))
    else
      Result.Put('text', RichOf(Field('text')));
    Amount('fontSize');
    Choice('align');
  end;

  procedure NeedPicture(const Id: string);
  begin
    if Member(Doc.Find('resources'), Id) = nil then
      Fail('resource_not_found', 'resource ''' + Id + ''' not found in board');
  end;

  function Table: TJson;
  var
    Rows, Columns, R, C: Integer;
    Header: Boolean;
    Patch, Cells, Cell, Data: TJson;
    Bare: TJson;
  begin
    if (Member(Given, 'rowIds') <> nil) and (Member(Given, 'colIds') <> nil) then
      Exit(Given.Clone);
    Rows := Trunc(EnsureRange(NumberOf(Given, 'rows', NumberOf(Step, 'rows', 3)), 0, 1000));
    Columns := Trunc(EnsureRange(NumberOf(Given, 'cols', NumberOf(Step, 'cols', 3)), 0, 1000));
    Header := True;
    if (Field('headerRow') <> nil) and (Field('headerRow').Kind = jkBoolean) then
      Header := Field('headerRow').AsBoolean;
    Bare := NewTableProps(Rows, Columns, Header);
    Patch := TJson.CreateObject;
    try
      if Field('cells') <> nil then
      begin
        if not IsList(Field('cells')) then
          Invalid('invalid table cells');
        Patch.Put('cells', Field('cells').Clone);
      end
      else if IsList(Field('data')) then
      begin
        Data := Field('data');
        Cells := TJson.CreateArray;
        Patch.Put('cells', Cells);
        for R := 0 to Min(Rows, Data.Count) - 1 do
          if IsList(Data[R]) then
            for C := 0 to Min(Columns, Data[R].Count) - 1 do
              if IsText(Data[R][C]) then
              begin
                Cell := Cells.Add(TJson.CreateObject);
                Cell.Put('row', R);
                Cell.Put('col', C);
                Cell.Put('text', Data[R][C].AsString);
              end;
      end
      else
        Exit(Bare.Clone);
      if IsNumber(Field('fontSize')) then
        Patch.Put('fontSize', Field('fontSize').AsNumber);
      Result := PatchedTable(Bare, Patch);
    finally
      Patch.Free;
      Bare.Free;
    end;
  end;

var
  Value: TJson;
  Width: Double;
begin
  Given := Step.Find('props');
  if not IsRecord(Given) then
    Given := nil;
  if Kind = 'table' then
    Exit(Table);
  Result := TJson.CreateObject;
  try
    if Kind = 'sticky' then
    begin
      Words('color', '#FEF08A');
      Letters;
    end
    else if Kind = 'text' then
    begin
      Letters;
      Words('color');
      Words('background');
      Words('borderColor');
    end
    else if Kind = 'shape' then
    begin
      Choice('shape', 'rounded_rectangle');
      Words('fill', '#EFF6FF');
      Words('stroke', '#2563EB');
      Result.Put('strokeWidth', 2);
      Amount('strokeWidth');
      Choice('lineStyle');
      Letters;
    end
    else if Kind = 'connector' then
    begin
      if Either('start', 'from') = nil then
        Invalid('connector requires start/from');
      if Either('end', 'to') = nil then
        Invalid('connector requires end/to');
      Result.Put('start', EndOf(Doc, Either('start', 'from')));
      Result.Put('end', EndOf(Doc, Either('end', 'to')));
      Choice('routing', 'straight');
      Choice('startHead', 'none');
      Choice('endHead', 'arrow');
      Words('color', '#334155');
      Result.Put('strokeWidth', 2);
      Amount('strokeWidth');
      Choice('lineStyle', 'solid');
      Value := Either('label', 'text');
      if Value <> nil then
        Result.Put('label', RichOf(Value));
      Choice('waypoints');
    end
    else if Kind = 'stroke' then
    begin
      Choice('tool', 'pen');
      Words('color', '#1E293B');
      Width := 3;
      if IsNumber(Field('strokeWidth')) then
        Width := Field('strokeWidth').AsNumber
      else if Field('strokeWidth') = nil then
        Width := NumberOf(Given, 'width', 3);
      Result.Put('width', Width);
      if TextIn(Result, 'tool') = 'highlighter' then
        Result.Put('opacity', 0.4)
      else
        Result.Put('opacity', 1);
      Amount('opacity');
      if Field('points') = nil then
        Invalid('stroke requires points');
      Choice('points');
    end
    else if Kind = 'image' then
    begin
      Words('resourceId');
      if Result.Find('resourceId') = nil then
        Invalid('image requires resourceId');
      NeedPicture(TextIn(Result, 'resourceId'));
      Words('alt');
    end
    else if Kind = 'sticker' then
    begin
      Words('stickerId');
      Words('tint');
    end
    else if Kind = 'link' then
    begin
      Words('url');
      Words('title', TextIn(Result, 'url'));
      Words('description');
      Words('previewResourceId');
      if Result.Find('previewResourceId') <> nil then
        NeedPicture(TextIn(Result, 'previewResourceId'));
    end;
  except
    Result.Free;
    raise;
  end;
end;

procedure NeedPositive(Value: Double; const What: string);
begin
  if Value <= 0 then
    Invalid(What + ' must be > 0');
end;

{ For what the original puts aside and a check of the whole board finds }
procedure Recheck(Doc: TJson);
begin
  try
    ValidateBoard(Doc);
  except
    on E: EBoardError do
      Invalid(E.Message);
  end;
end;

function StepObject(Doc, Step: TJson): TJson;
begin
  if not IsText(Step.Find('id')) then
    Invalid(TextIn(Step, 'op') + ' requires ''id''');
  Result := FindObject(Doc, TextIn(Step, 'id'));
  if Result = nil then
    Fail('target_not_found', 'object ''' + TextIn(Step, 'id') + ''' not found');
end;

procedure AddObject(Doc, Step: TJson; const DefaultPage: string; Ids: TIdSet;
  var Report: TBoardStep);
var
  Kind, PageId, Id: string;
  Page, Made, Anchor, Near, Props: TJson;
  Width, Height: Double;
  Place: TBoardPoint;
  Frame: TBoardRect;
begin
  if not IsText(Step.Find('kind')) then
    Invalid('add requires ''kind''');
  Kind := TextIn(Step, 'kind');
  DefaultSize(Kind, Width, Height);
  Page := PageOf(Doc, Step, DefaultPage);
  PageId := TextIn(Page, 'id');
  Width := NumberOf(Step, 'width', Width);
  Height := NumberOf(Step, 'height', Height);
  if (Kind <> 'connector') and ((Width <= 0) or (Height <= 0)) then
    Invalid('width and height must be positive finite numbers');
  Near := Step.Find('near');
  if IsNumber(Step.Find('x')) and IsNumber(Step.Find('y')) then
    Place := BoardPoint(NumberOf(Step, 'x'), NumberOf(Step, 'y'))
  else if IsRecord(Step.Find('at')) then
  begin
    if not IsNumber(Member(Step.Find('at'), 'x')) or not IsNumber(Member(Step.Find('at'), 'y')) then
      Invalid('at.x and at.y required');
    Place := BoardPoint(NumberOf(Step.Find('at'), 'x'), NumberOf(Step.Find('at'), 'y'));
  end
  else if Near <> nil then
  begin
    if not IsText(Near.Find('targetId')) or (Near.Find('side') <> nil) and
      (Pos(' ' + TextIn(Near, 'side', '?') + ' ', ' right below left above ') = 0) then
      Invalid('invalid near spec');
    Anchor := FindObject(Doc, TextIn(Near, 'targetId'));
    if (Anchor = nil) or (TextIn(Anchor, 'pageId') <> PageId) then
      Fail('target_not_found', 'near target ''' + TextIn(Near, 'targetId') + ''' not found on page');
    Frame := FrameOf(Anchor);
    Frame.W := Max(Frame.W, 1);
    Frame.H := Max(Frame.H, 1);
    Place := NearPlace(Doc, PageId, TextIn(Near, 'side', 'right'), Frame, Max(Width, 1),
      Max(Height, 1), NumberOf(Near, 'gap', DefaultGap));
  end
  else if Kind = 'connector' then
    Place := BoardPoint(0, 0)
  else
    Place := FreePlace(Doc, Page, Max(Width, 1), Max(Height, 1));
  if IsText(Step.Find('id')) then
  begin
    Id := TextIn(Step, 'id');
    if not Ids.Take(Id) then
      Invalid('invalid or duplicate object id ''' + Id + '''');
  end
  else
    Id := Ids.Next('obj');
  Props := PropsFor(Kind, Step, Doc);
  Made := TJson.CreateObject;
  Made.Put('id', Id);
  Made.Put('pageId', PageId);
  Made.Put('kind', Kind);
  Made.Put('orderKey', OrderBetween(LastKey(Doc, PageId), ''));
  Made.Put('x', Place.X);
  Made.Put('y', Place.Y);
  Made.Put('width', Width);
  Made.Put('height', Height);
  Made.Put('rotation', NumberOf(Step, 'rotation'));
  if IsText(Step.Find('groupId')) then
    Made.Put('groupId', TextIn(Step, 'groupId'));
  Made.Put('props', Props);
  BoardObjects(Doc).Add(Made);
  try
    Recheck(Doc);
  except
    BoardObjects(Doc).Delete(BoardObjects(Doc).Count - 1);
    raise;
  end;
  Report.Created := Id;
end;

procedure UpdateObject(Doc, Step: TJson; var Report: TBoardStep);
const
  Geometry: array[0..4] of string = ('x', 'y', 'width', 'height', 'rotation');
  Direct: array[0..13] of string = ('color', 'fill', 'stroke', 'strokeWidth', 'shape', 'fontSize',
    'align', 'lineStyle', 'url', 'title', 'description', 'alt', 'tint', 'stickerId');
var
  Item, Changed, Props, Given: TJson;
  I, Index: Integer;
  Kind, Key: string;
begin
  Item := StepObject(Doc, Step);
  Index := BoardObjects(Doc).IndexOf(Item);
  Kind := TextIn(Item, 'kind');
  Changed := Item.Clone;
  try
    for I := 0 to High(Geometry) do
      if IsNumber(Step.Find(Geometry[I])) then
      begin
        if (I in [2, 3]) and (Kind <> 'connector') then
          NeedPositive(NumberOf(Step, Geometry[I]), Geometry[I]);
        Changed.Put(Geometry[I], NumberOf(Step, Geometry[I]));
      end;
    if Step.Find('groupId') <> nil then
      if IsText(Step.Find('groupId')) then
        Changed.Put('groupId', TextIn(Step, 'groupId'))
      else
        Changed.Remove('groupId');
    if (Kind = 'table') and (Step.Find('tablePatch') <> nil) then
      Changed.Put('props', PatchedTable(Changed.Find('props'), Step.Find('tablePatch')));
    Props := Changed.Find('props');
    Given := Step.Find('props');
    if IsRecord(Given) then
      for I := 0 to Given.Count - 1 do
      begin
        Key := Given.Keys[I];
        if (Key = 'text') or (Key = 'label') then
          Props.Put(Key, RichOf(Given[I]))
        else
          Props.Put(Key, Given[I].Clone);
      end;
    if Step.Find('text') <> nil then
      if Kind = 'connector' then
        Props.Put('label', RichOf(Step.Find('text')))
      else
        Props.Put('text', RichOf(Step.Find('text')));
    for I := 0 to High(Direct) do
      if Step.Find(Direct[I]) <> nil then
        Props.Put(Direct[I], Step.Find(Direct[I]).Clone);
    if IsText(Step.Find('resourceId')) then
    begin
      if Member(Doc.Find('resources'), TextIn(Step, 'resourceId')) = nil then
        Fail('resource_not_found', 'resource ''' + TextIn(Step, 'resourceId') + ''' not found');
      Props.Put('resourceId', TextIn(Step, 'resourceId'));
    end;
  except
    Changed.Free;
    raise;
  end;
  Item := BoardObjects(Doc).Extract(Index);
  BoardObjects(Doc).Insert(Index, Changed);
  try
    Recheck(Doc);
    Item.Free;
  except
    BoardObjects(Doc).Delete(Index);
    BoardObjects(Doc).Insert(Index, Item);
    raise;
  end;
  Report.Target := TextIn(Step, 'id');
end;

procedure MoveObject(Doc, Step: TJson; var Report: TBoardStep);
var
  Item: TJson;
  PageId: string;
begin
  Item := StepObject(Doc, Step);
  if IsText(Step.Find('pageId')) then
  begin
    PageId := TextIn(PageOf(Doc, Step, ''), 'id');
    Item.Put('orderKey', OrderBetween(LastKey(Doc, PageId), ''));
    Item.Put('pageId', PageId);
  end;
  Item.Put('x', NumberOf(Step, 'x', NumberOf(Item, 'x')) + NumberOf(Step, 'dx'));
  Item.Put('y', NumberOf(Step, 'y', NumberOf(Item, 'y')) + NumberOf(Step, 'dy'));
  PageId := TextIn(Item, 'pageId');
  if FlagIn(Step, 'toFront') then
    Item.Put('orderKey', OrderBetween(LastKey(Doc, PageId, Item), ''))
  else if FlagIn(Step, 'toBack') then
    Item.Put('orderKey', OrderBetween('', FirstKey(Doc, PageId, Item)));
  Report.Target := TextIn(Step, 'id');
end;

procedure SetPageLook(Doc, Page, Step: TJson; const Format: string);
var
  Width, Height: Double;
  Ground: TJson;
begin
  if not FormatSize(Format, Width, Height) then
    Invalid('invalid page format: ' + Format);
  Width := NumberOf(Step, 'width', Width);
  Height := NumberOf(Step, 'height', Height);
  if (Width <= 0) or (Height <= 0) then
    Invalid('page width and height must be positive');
  Ground := Step.Find('background');
  if (TextIn(Ground, 'kind') = 'image') and
    (Member(Doc.Find('resources'), TextIn(Ground, 'resourceId')) = nil) then
    Fail('resource_not_found', 'background resource not found');
  Page.Put('format', Format);
  Page.Put('width', Width);
  Page.Put('height', Height);
  if Ground <> nil then
    Page.Put('background', Ground.Clone);
end;

function PlainGround: TJson;
begin
  Result := TJson.CreateObject;
  Result.Put('kind', 'solid');
  Result.Put('color', BoardPaperColor);
end;

procedure AddPage(Doc, Step: TJson; Ids: TIdSet; var Report: TBoardStep);
var
  Page, List: TJson;
  At: Integer;
  Id, Before, After: string;
begin
  List := BoardPages(Doc);
  At := List.Count;
  if IsText(Step.Find('afterPageId')) then
  begin
    At := IndexById(List, TextIn(Step, 'afterPageId')) + 1;
    if At = 0 then
      Fail('page_not_found', 'afterPageId not found');
  end;
  Page := TJson.CreateObject;
  try
    if IsText(Step.Find('id')) then
    begin
      Id := TextIn(Step, 'id');
      if not Ids.Take(Id) then
        Invalid('invalid or duplicate page id ''' + Id + '''');
    end
    else
      Id := Ids.Next('page');
    Page.Put('id', Id);
    Page.Put('title', TextIn(Step, 'title'));
    Before := '';
    After := '';
    if At > 0 then
      Before := TextIn(List[At - 1], 'orderKey');
    if At < List.Count then
      After := TextIn(List[At], 'orderKey');
    Page.Put('orderKey', OrderBetween(Before, After));
    SetPageLook(Doc, Page, Step, TextIn(Step, 'format', 'freeform'));
    if Page.Find('background') = nil then
      Page.Put('background', PlainGround);
  except
    Page.Free;
    raise;
  end;
  List.Insert(At, Page);
  try
    Recheck(Doc);
  except
    List.Delete(At);
    raise;
  end;
  Report.Created := Id;
end;

procedure RunStep(Doc, Step: TJson; const DefaultPage: string; Ids: TIdSet;
  var Report: TBoardStep);
var
  Page, List: TJson;
  I: Integer;
begin
  if not IsRecord(Step) then
    Invalid('operation must be a JSON object');
  if not IsText(Step.Find('op')) then
    Fail('unknown_op', 'missing ''op'' field');
  Report.Op := TextIn(Step, 'op');
  if Report.Op = 'add' then
    AddObject(Doc, Step, DefaultPage, Ids, Report)
  else if Report.Op = 'update' then
    UpdateObject(Doc, Step, Report)
  else if Report.Op = 'move' then
    MoveObject(Doc, Step, Report)
  else if Report.Op = 'delete' then
  begin
    BoardObjects(Doc).Delete(BoardObjects(Doc).IndexOf(StepObject(Doc, Step)));
    Report.Target := TextIn(Step, 'id');
  end
  else if Report.Op = 'add_page' then
    AddPage(Doc, Step, Ids, Report)
  else if (Report.Op = 'rename_page') or (Report.Op = 'delete_page') or
    (Report.Op = 'set_page_format') then
  begin
    Page := PageOf(Doc, Step, DefaultPage);
    Report.Target := TextIn(Page, 'id');
    if Report.Op = 'rename_page' then
    begin
      if not IsText(Step.Find('title')) then
        Invalid('rename_page requires ''title''');
      Page.Put('title', TextIn(Step, 'title'));
    end
    else if Report.Op = 'set_page_format' then
    begin
      if not IsText(Step.Find('format')) then
        Invalid('set_page_format requires ''format''');
      SetPageLook(Doc, Page, Step, TextIn(Step, 'format'));
    end
    else
    begin
      if BoardPages(Doc).Count <= 1 then
        Fail('last_page_delete', 'cannot delete the last remaining page');
      BoardPages(Doc).Delete(BoardPages(Doc).IndexOf(Page));
      List := BoardObjects(Doc);
      for I := List.Count - 1 downto 0 do
        if TextIn(List[I], 'pageId') = Report.Target then
          List.Delete(I);
    end;
  end
  else
    Fail('unknown_op', 'unknown operation ''' + Report.Op + '''');
end;

function WorkingCopy(Doc: TJson): TJson;
begin
  Result := Doc.Clone;
  if Result.Find('objects') = nil then
    Result.Put('objects', TJson.CreateArray);
  if Result.Find('resources') = nil then
    Result.Put('resources', TJson.CreateObject);
end;

function PlanBoardEdit(Doc, Steps: TJson; const DefaultPage: string; Mode: TBatchMode): TBoardPlan;
var
  Ids: TIdSet;
  I: Integer;
begin
  Result.Ok := True;
  Result.Changed := False;
  Result.Doc := WorkingCopy(Doc);
  SetLength(Result.Steps, Steps.Count);
  Ids := TIdSet.Create(Result.Doc);
  try
    for I := 0 to Steps.Count - 1 do
    begin
      Result.Steps[I] := Default(TBoardStep);
      Result.Steps[I].Op := TextIn(Steps[I], 'op', 'unknown');
      try
        RunStep(Result.Doc, Steps[I], DefaultPage, Ids, Result.Steps[I]);
        Result.Changed := True;
      except
        on E: EBoardError do
        begin
          Result.Ok := False;
          Result.Steps[I].Target := '';
          Result.Steps[I].Created := '';
          Result.Steps[I].Code := E.Code;
          Result.Steps[I].Message := E.Message;
          if Mode = bmBestEffort then
            Continue;
          SetLength(Result.Steps, I + 1);
          if Mode = bmAllOrNothing then
          begin
            Result.Doc.Free;
            Result.Doc := Doc.Clone;
            Result.Changed := False;
          end;
          Break;
        end;
      end;
    end;
    Result.Changed := Result.Changed and not SameJson(Result.Doc, Doc);
  finally
    Ids.Free;
  end;
end;

{ Templates }

type
  TTemplateBuilder = class
  private
    FDoc: TJson;
    FIds: TIdSet;
    FKeys: TStringList;
    FWaiting: TList;
    FPage, FLast: string;
    FBlocks: Integer;
    function NewObject(const Kind: string; const Frame: TBoardRect; Rotation: Double;
      Props: TJson; const Key: string): TJson;
    function Expand(List: TJson; Depth: Integer): TJson;
    procedure CheckBlocks(List: TJson);
    procedure CheckLinks(List: TJson);
    procedure EmitLeaf(Block: TJson; const Frame: TBoardRect);
    procedure Layout(Block: TJson; Place: TBoardRect; out Width, Height: Double);
    procedure Children(Block: TJson; const Place: TBoardRect; Flow: TList);
    procedure EmitConnectors;
  public
    constructor Create(ADoc: TJson);
    destructor Destroy; override;
  end;

procedure BadTemplate(const Message: string);
begin
  Fail('invalid_template', Message);
end;

constructor TTemplateBuilder.Create(ADoc: TJson);
begin
  inherited Create;
  FDoc := ADoc;
  FIds := TIdSet.Create(ADoc);
  FKeys := TStringList.Create;
  FKeys.CaseSensitive := True;
  FWaiting := TList.Create;
end;

destructor TTemplateBuilder.Destroy;
begin
  FWaiting.Free;
  FKeys.Free;
  FIds.Free;
  inherited;
end;

function IsBlockType(const Name: string): Boolean;
const
  Types: array[0..13] of string = ('stack', 'grid', 'title', 'card', 'zone', 'sticky', 'text',
    'shape', 'connector', 'stroke', 'image', 'table', 'sticker', 'link');
var
  I: Integer;
begin
  Result := False;
  for I := 0 to High(Types) do
    if Types[I] = Name then
      Exit(True);
end;

function TTemplateBuilder.Expand(List: TJson; Depth: Integer): TJson;
var
  I, J, N, Count: Integer;
  Block, Copied, Inner: TJson;
  Key: string;
begin
  if Depth > MaxTemplateDepth then
    BadTemplate('template container nesting exceeds maximum depth 16');
  Result := TJson.CreateArray;
  try
    if not IsList(List) then
      Exit;
    for I := 0 to List.Count - 1 do
    begin
      Block := List[I];
      Key := TextIn(Block, 'key');
      if not IsBlockType(TextIn(Block, 'type')) then
        BadTemplate('unknown template block type ''' + TextIn(Block, 'type') + '''');
      if Trim(Key) = '' then
        BadTemplate('template block key must be non-empty');
      if (TextIn(Block, 'type') = 'grid') and (NumberOf(Block, 'columns') < 1) then
        BadTemplate('grid block ''' + Key + ''' requires columns >= 1');
      Count := 1;
      if IsRecord(Block.Find('repeat')) then
        Count := Trunc(NumberOf(Block.Find('repeat'), 'count'));
      if Count < 1 then
        BadTemplate('block ''' + Key + ''' repeat.count must be >= 1');
      for N := 1 to Count do
      begin
        Inc(FBlocks);
        if FBlocks > MaxTemplateBlocks then
          BadTemplate('template exceeds maximum block count 2000');
        Copied := Result.Add(Block.Clone);
        Copied.Remove('repeat');
        if Count > 1 then
          Copied.Put('key', Key + '#' + IntToStr(N));
        if IsList(Block.Find('children')) then
        begin
          Inner := Expand(Block.Find('children'), Depth + 1);
          if Count > 1 then
            for J := 0 to Inner.Count - 1 do
              Inner[J].Put('key', TextIn(Inner[J], 'key') + '#' + IntToStr(N));
          Copied.Put('children', Inner);
        end;
      end;
    end;
  except
    Result.Free;
    raise;
  end;
end;

procedure TTemplateBuilder.CheckBlocks(List: TJson);
var
  I: Integer;
  Frame: TJson;
begin
  if not IsList(List) then
    Exit;
  for I := 0 to List.Count - 1 do
  begin
    if FKeys.IndexOf(TextIn(List[I], 'key')) >= 0 then
      BadTemplate('duplicate template block key ''' + TextIn(List[I], 'key') + '''');
    FKeys.Add(TextIn(List[I], 'key'));
    Frame := List[I].Find('frame');
    if IsRecord(Frame) and ((NumberOf(Frame, 'w') <= 0) or (NumberOf(Frame, 'h') <= 0)) then
      BadTemplate('block ''' + TextIn(List[I], 'key') + ''' has invalid frame');
    CheckBlocks(List[I].Find('children'));
  end;
end;

procedure TTemplateBuilder.CheckLinks(List: TJson);
var
  I: Integer;
  Block: TJson;
  Kind, Key: string;

  procedure CheckEnd(const Name: string);
  var
    Target: string;
    Value: TJson;
  begin
    Value := Block.Find(Name);
    if Value = nil then
      BadTemplate('connector ''' + Key + ''' missing ''' + Name + '''');
    Target := TextOf(Value, TextIn(Value, 'key'));
    if Target <> '' then
    begin
      if FKeys.IndexOf(Target) < 0 then
        BadTemplate('connector ''' + Key + ''' references unknown block key ''' + Target + '''');
    end
    else if not IsNumber(Member(Value, 'x')) or not IsNumber(Member(Value, 'y')) then
      BadTemplate('connector ''' + Key + ''' has no end');
  end;

begin
  if not IsList(List) then
    Exit;
  for I := 0 to List.Count - 1 do
  begin
    Block := List[I];
    Kind := TextIn(Block, 'type');
    Key := TextIn(Block, 'key');
    if Kind = 'connector' then
    begin
      CheckEnd('from');
      CheckEnd('to');
    end
    else if Kind = 'image' then
    begin
      if TextIn(Block, 'resourceId') = '' then
        BadTemplate('image block ''' + Key + ''' requires resourceId');
      if Member(FDoc.Find('resources'), TextIn(Block, 'resourceId')) = nil then
        Fail('resource_not_found', 'image block ''' + Key + ''' resource not found');
    end
    else if (Kind = 'link') and (Trim(TextIn(Block, 'url')) = '') then
      BadTemplate('link block ''' + Key + ''' requires url')
    else if (Kind = 'sticker') and (Trim(TextIn(Block, 'stickerId')) = '') then
      BadTemplate('sticker block ''' + Key + ''' requires stickerId')
    else if (Kind = 'stroke') and (not IsList(Block.Find('points')) or
      (Block.Find('points').Count = 0)) then
      BadTemplate('stroke block ''' + Key + ''' requires non-empty points');
    CheckLinks(Block.Find('children'));
  end;
end;

function Flows(Block: TJson): Boolean;
begin
  Result := (TextIn(Block, 'type') <> 'connector') and not IsRecord(Block.Find('frame'));
end;

procedure PreferredSize(Block: TJson; out Width, Height: Double);
const
  Types: array[0..11] of string = ('title', 'card', 'zone', 'sticky', 'text', 'shape', 'table',
    'image', 'sticker', 'link', 'stroke', 'connector');
  Sizes: array[0..11, 0..1] of Double = ((640, 56), (320, 180), (420, 320), (220, 180), (320, 64),
    (240, 140), (520, 220), (360, 240), (120, 120), (320, 120), (160, 80), (0, 0));
var
  I, Count, Columns, Rows: Integer;
  Kind: string;
  Frame, List: TJson;
  Gap, Pad, W, H, MaxW, MaxH, SumW, SumH: Double;
begin
  Frame := Block.Find('frame');
  if IsRecord(Frame) then
  begin
    Width := NumberOf(Frame, 'w');
    Height := NumberOf(Frame, 'h');
    Exit;
  end;
  Kind := TextIn(Block, 'type');
  Width := 240;
  Height := 140;
  for I := 0 to High(Types) do
    if Types[I] = Kind then
    begin
      Width := Sizes[I, 0];
      Height := Sizes[I, 1];
    end;
  if (Kind = 'stack') or (Kind = 'grid') then
  begin
    Gap := NumberOf(Block, 'gap', DefaultGap);
    Pad := NumberOf(Block, 'padding');
    Count := 0;
    MaxW := 0;
    MaxH := 0;
    SumW := 0;
    SumH := 0;
    List := Block.Find('children');
    if IsList(List) then
      for I := 0 to List.Count - 1 do
        if Flows(List[I]) then
        begin
          Inc(Count);
          PreferredSize(List[I], W, H);
          MaxW := Max(MaxW, W);
          MaxH := Max(MaxH, H);
          SumW := SumW + W;
          SumH := SumH + H;
        end;
    if Kind = 'grid' then
    begin
      Width := 400;
      Height := 200;
      if Count > 0 then
      begin
        Columns := Max(Trunc(NumberOf(Block, 'columns', 2)), 1);
        Rows := (Count + Columns - 1) div Columns;
        Width := Max(MaxW, 200) * Columns + Gap * (Columns - 1) + Pad * 2;
        Height := Max(MaxH, 140) * Rows + Gap * (Rows - 1) + Pad * 2;
      end;
    end
    else if Count = 0 then
      Height := 120
    else if TextIn(Block, 'direction') = 'horizontal' then
    begin
      Width := SumW + Gap * (Count - 1) + Pad * 2;
      Height := MaxH + Pad * 2;
    end
    else
    begin
      Width := MaxW + Pad * 2;
      Height := SumH + Gap * (Count - 1) + Pad * 2;
    end;
  end;
  Width := NumberOf(Block, 'width', Width);
  Height := NumberOf(Block, 'height', Height);
end;

function TTemplateBuilder.NewObject(const Kind: string; const Frame: TBoardRect;
  Rotation: Double; Props: TJson; const Key: string): TJson;
var
  Id: string;
begin
  Id := FIds.Next('tpl');
  FLast := OrderBetween(FLast, '');
  FKeys.Values[Key] := Id;
  Result := BoardObjects(FDoc).Add(TJson.CreateObject);
  Result.Put('id', Id);
  Result.Put('pageId', FPage);
  Result.Put('kind', Kind);
  Result.Put('orderKey', FLast);
  Result.Put('x', Frame.X);
  Result.Put('y', Frame.Y);
  Result.Put('width', Frame.W);
  Result.Put('height', Frame.H);
  Result.Put('rotation', Rotation);
  Result.Put('props', Props);
end;

procedure TTemplateBuilder.EmitLeaf(Block: TJson; const Frame: TBoardRect);
var
  Kind, Made, Text: string;
  P, Step: TJson;
  I: Integer;

  procedure Look(const Key, Target, Default: string);
  begin
    if IsText(Block.Find(Key)) then
      P.Put(Target, TextIn(Block, Key))
    else if Default <> '' then
      P.Put(Target, Default);
  end;

  procedure Size(const Key, Target: string; Default: Double);
  begin
    if IsNumber(Block.Find(Key)) or (Default > 0) then
      P.Put(Target, NumberOf(Block, Key, Default));
  end;

  procedure Letters(const Text: string; Default: Double; const Align: string);
  begin
    P.Put('text', PlainToRich(Text));
    Size('fontSize', 'fontSize', Default);
    Look('align', 'align', Align);
  end;

  procedure Box(const Shape, Fill, Stroke: string; Width: Double);
  begin
    Made := 'shape';
    P.Put('shape', Shape);
    Look('fill', 'fill', Fill);
    Look('stroke', 'stroke', Stroke);
    Size('strokeWidth', 'strokeWidth', Width);
  end;

begin
  Kind := TextIn(Block, 'type');
  Made := Kind;
  P := TJson.CreateObject;
  try
    if Kind = 'title' then
    begin
      Made := 'text';
      Letters(TextIn(Block, 'text', TextIn(Block, 'title')), 28, 'left');
      Look('color', 'color', '#0F172A');
    end
    else if Kind = 'card' then
    begin
      Box('rounded_rectangle', '#FFFFFF', '#CBD5E1', 1.5);
      if IsText(Block.Find('title')) then
      begin
        Text := TextIn(Block, 'title');
        if IsText(Block.Find('body')) then
          Text := Text + #10 + TextIn(Block, 'body');
      end
      else
        Text := TextIn(Block, 'text', TextIn(Block, 'body'));
      Letters(Text, 16, 'left');
    end
    else if Kind = 'zone' then
    begin
      Box('rounded_rectangle', '#F8FAFC', '#94A3B8', 1.5);
      P.Put('lineStyle', 'dashed');
      Letters(TextIn(Block, 'title', TextIn(Block, 'text')), 18, 'left');
    end
    else if Kind = 'sticky' then
    begin
      Look('color', 'color', '#FEF08A');
      Letters(TextIn(Block, 'text'), 0, '');
    end
    else if Kind = 'text' then
    begin
      Letters(TextIn(Block, 'text'), 0, '');
      Look('color', 'color', '');
      Look('fill', 'background', '');
      Look('stroke', 'borderColor', '');
    end
    else if Kind = 'shape' then
    begin
      Box(TextIn(Block, 'shape', 'rounded_rectangle'), '#EFF6FF', '#2563EB', 2);
      Letters(TextIn(Block, 'text'), 0, '');
    end
    else if Kind = 'stroke' then
    begin
      Look('tool', 'tool', 'pen');
      Look('color', 'color', '#1E293B');
      Size('strokeWidth', 'width', 3);
      if TextIn(P, 'tool') = 'highlighter' then
        P.Put('opacity', 0.4)
      else
        P.Put('opacity', 1);
      P.Put('points', Block.Find('points').Clone);
    end
    else if Kind = 'image' then
    begin
      Look('resourceId', 'resourceId', '');
      Look('alt', 'alt', '');
    end
    else if Kind = 'table' then
    begin
      FreeAndNil(P);
      Step := Block.Clone;
      try
        if not IsNumber(Step.Find('rows')) and IsList(Step.Find('data')) then
          Step.Put('rows', Max(Step.Find('data').Count, 1));
        if not IsNumber(Step.Find('cols')) and IsList(Step.Find('data')) then
        begin
          Step.Put('cols', 1);
          for I := 0 to Step.Find('data').Count - 1 do
            Step.Put('cols', Max(NumberOf(Step, 'cols'), Step.Find('data')[I].Count));
        end;
        P := PropsFor('table', Step, FDoc);
        if IsNumber(Block.Find('fontSize')) then
          P.Put('fontSize', NumberOf(Block, 'fontSize'));
      finally
        Step.Free;
      end;
    end
    else if Kind = 'sticker' then
    begin
      Look('stickerId', 'stickerId', '');
      Look('tint', 'tint', '');
    end
    else
    begin
      Look('url', 'url', '');
      Look('title', 'title', TextIn(Block, 'url'));
      Look('description', 'description', '');
    end;
  except
    P.Free;
    raise;
  end;
  NewObject(Made, BoardRect(Frame.X, Frame.Y, Max(Frame.W, 1), Max(Frame.H, 1)),
    NumberOf(Block.Find('frame'), 'rotation'), P, TextIn(Block, 'key'));
end;

{ Lays out what has its own place, and gives the rest }
procedure TTemplateBuilder.Children(Block: TJson; const Place: TBoardRect; Flow: TList);
var
  I: Integer;
  List: TJson;
  W, H: Double;
begin
  List := Block.Find('children');
  if IsList(List) then
    for I := 0 to List.Count - 1 do
      if TextIn(List[I], 'type') = 'connector' then
        FWaiting.Add(List[I])
      else if Flows(List[I]) then
        Flow.Add(List[I])
      else
        Layout(List[I], Place, W, H);
end;

procedure TTemplateBuilder.Layout(Block: TJson; Place: TBoardRect; out Width, Height: Double);
var
  Kind: string;
  Frame, List: TJson;
  Flow: TList;
  I, J, Columns, Zone: Integer;
  Gap, Pad, W, H, PreferW, PreferH, UsedW, UsedH, X, Y, Row: Double;
  Inner: TBoardRect;
  HasFrame: Boolean;
begin
  Width := 0;
  Height := 0;
  Kind := TextIn(Block, 'type');
  if Kind = 'connector' then
  begin
    FWaiting.Add(Block);
    Exit;
  end;
  Frame := Block.Find('frame');
  HasFrame := IsRecord(Frame);
  if HasFrame then
    Place := BoardRect(NumberOf(Frame, 'x'), NumberOf(Frame, 'y'), NumberOf(Frame, 'w'),
      NumberOf(Frame, 'h'));
  Gap := NumberOf(Block, 'gap', DefaultGap);
  if (Kind = 'stack') or (Kind = 'grid') then
  begin
    Pad := NumberOf(Block, 'padding');
    Inner := BoardRect(Place.X + Pad, Place.Y + Pad, Max(Place.W - Pad * 2, 80),
      Max(Place.H - Pad * 2, 80));
    if Kind = 'grid' then
      Inner.H := Place.H;
    Flow := TList.Create;
    try
      Children(Block, Inner, Flow);
      X := Inner.X;
      Y := Inner.Y;
      if Kind = 'grid' then
      begin
        Columns := Max(Trunc(NumberOf(Block, 'columns', 2)), 1);
        W := Max((Inner.W - Gap * (Columns - 1)) / Columns, 120);
        I := 0;
        while I < Flow.Count do
        begin
          Row := 140;
          for J := I to Min(I + Columns, Flow.Count) - 1 do
          begin
            PreferredSize(TJson(Flow[J]), PreferW, PreferH);
            Row := Max(Row, PreferH);
          end;
          for J := I to Min(I + Columns, Flow.Count) - 1 do
            Layout(TJson(Flow[J]), BoardRect(X + (J - I) * (W + Gap), Y, W, Row), UsedW, UsedH);
          Y := Y + Row + Gap;
          Inc(I, Columns);
        end;
        Width := Inner.W + Pad * 2;
        Height := Max(Y - Inner.Y - Gap, 0) + Pad * 2;
      end
      else
      begin
        W := 0;
        H := 0;
        for I := 0 to Flow.Count - 1 do
        begin
          PreferredSize(TJson(Flow[I]), PreferW, PreferH);
          if TextIn(Block, 'direction') = 'horizontal' then
          begin
            if not IsNumber(TJson(Flow[I]).Find('width')) then
              PreferW := Max((Inner.W - Gap * (Flow.Count - 1)) / Flow.Count, 120);
            Layout(TJson(Flow[I]), BoardRect(X, Y, PreferW, PreferH), UsedW, UsedH);
            X := X + UsedW + Gap;
            W := X - Inner.X - Gap;
            H := Max(H, UsedH);
          end
          else
          begin
            if not IsNumber(TJson(Flow[I]).Find('width')) then
              PreferW := Inner.W;
            Layout(TJson(Flow[I]), BoardRect(X, Y, PreferW, PreferH), UsedW, UsedH);
            Y := Y + UsedH + Gap;
            W := Max(W, UsedW);
            H := Y - Inner.Y - Gap;
          end;
        end;
        Width := W + Pad * 2;
        Height := H + Pad * 2;
      end;
    finally
      Flow.Free;
    end;
    Exit;
  end;
  PreferredSize(Block, PreferW, PreferH);
  if Kind = 'zone' then
  begin
    Width := Place.W;
    if not HasFrame then
      Width := Max(Place.W, PreferW);
    Height := PreferH;
    if HasFrame then
      Height := Place.H;
    Pad := NumberOf(Block, 'padding', 24);
    Zone := BoardObjects(FDoc).Count;
    EmitLeaf(Block, BoardRect(Place.X, Place.Y, Width, Height));
    List := Block.Find('children');
    if not IsList(List) or (List.Count = 0) then
      Exit;
    Y := Place.Y + 40 + Pad;
    for I := 0 to List.Count - 1 do
      if TextIn(List[I], 'type') = 'connector' then
        FWaiting.Add(List[I])
      else
      begin
        PreferredSize(List[I], W, H);
        Layout(List[I], BoardRect(Place.X + Pad, Y, Max(Width - Pad * 2, 80), H), UsedW, UsedH);
        Y := Y + UsedH + Gap;
      end;
    Height := Max(Y - Place.Y - Gap + Pad, PreferH);
    BoardObjects(FDoc)[Zone].Put('height', Height);
    Exit;
  end;
  if HasFrame then
  begin
    Width := Place.W;
    Height := Place.H;
  end
  else
  begin
    Width := Min(Place.W, PreferW);
    Height := PreferH;
  end;
  EmitLeaf(Block, BoardRect(Place.X, Place.Y, Width, Height));
end;

procedure TTemplateBuilder.EmitConnectors;
var
  I: Integer;
  Block, P: TJson;

  function Resolve(Value: TJson): TJson;
  var
    Target: string;
  begin
    Target := TextOf(Value, TextIn(Value, 'key'));
    if Target = '' then
      Exit(Value.Clone);
    if FKeys.Values[Target] = '' then
      BadTemplate('connector target ''' + Target + ''' did not emit an object');
    Result := TJson.CreateObject;
    Result.Put('objectId', FKeys.Values[Target]);
    if IsNumber(Member(Value, 'anchorX')) then
      Result.Put('anchorX', NumberOf(Value, 'anchorX'));
    if IsNumber(Member(Value, 'anchorY')) then
      Result.Put('anchorY', NumberOf(Value, 'anchorY'));
  end;

begin
  for I := 0 to FWaiting.Count - 1 do
  begin
    Block := TJson(FWaiting[I]);
    P := TJson.CreateObject;
    try
      P.Put('start', Resolve(Block.Find('from')));
      P.Put('end', Resolve(Block.Find('to')));
      P.Put('routing', TextIn(Block, 'routing', 'straight'));
      P.Put('startHead', TextIn(Block, 'startHead', 'none'));
      P.Put('endHead', TextIn(Block, 'endHead', 'arrow'));
      P.Put('color', TextIn(Block, 'color', '#334155'));
      P.Put('strokeWidth', NumberOf(Block, 'strokeWidth', 2));
      P.Put('lineStyle', 'solid');
      if IsText(Block.Find('label')) then
        P.Put('label', PlainToRich(TextIn(Block, 'label')));
    except
      P.Free;
      raise;
    end;
    NewObject('connector', BoardRect(0, 0, 0, 0), 0, P, TextIn(Block, 'key'));
  end;
  FWaiting.Clear;
end;

function BoardWithTemplate(Doc, Template: TJson; const ActivePage: string;
  out NewPage: string): TJson;
var
  Builder: TTemplateBuilder;
  Pages, Blocks, Given, Page, Defaults, Look: TJson;
  Ready: array of TJson;
  Seen: TStringList;
  I, J: Integer;
  OnCurrent, Any: Boolean;
  Report: TBoardStep;
  Y, W, H, UsedW, UsedH: Double;

  { What the page says, or else what all pages say }
  function Wanted(const Key: string): TJson;
  begin
    Result := Member(Given, Key);
    if (Result = nil) or (Result.Kind = jkNull) then
      Result := Member(Defaults, Key);
  end;

begin
  NewPage := '';
  if not IsRecord(Template) or not IsList(Template.Find('pages')) or
    not IsNumber(Template.Find('schemaVersion')) then
    BadTemplate('invalid template JSON');
  if NumberOf(Template, 'schemaVersion') <> 1 then
    BadTemplate('unsupported template schemaVersion');
  Pages := Template.Find('pages');
  if Pages.Count = 0 then
    BadTemplate('template must contain at least one page');
  Defaults := Template.Find('pageDefaults');
  Result := WorkingCopy(Doc);
  Builder := nil;
  Seen := TStringList.Create;
  try
    try
      Builder := TTemplateBuilder.Create(Result);
      Seen.CaseSensitive := True;
      SetLength(Ready, Pages.Count);
      for I := 0 to Pages.Count - 1 do
      begin
        if (Trim(TextIn(Pages[I], 'key')) = '') or
          (Seen.IndexOf(TextIn(Pages[I], 'key')) >= 0) then
          BadTemplate('invalid or duplicate template page key');
        Seen.Add(TextIn(Pages[I], 'key'));
        Ready[I] := Builder.Expand(Pages[I].Find('blocks'), 0);
        Builder.FKeys.Clear;
        Builder.CheckBlocks(Ready[I]);
        Builder.CheckLinks(Ready[I]);
      end;
      if TextIn(Result, 'title') = '' then
        Result.Put('title', TextIn(Template, 'title'));
      for I := 0 to Pages.Count - 1 do
      begin
        Given := Pages[I];
        Blocks := Ready[I];
        Builder.FKeys.Clear;
        OnCurrent := (I = 0) and (TextIn(Template, 'target') = 'current_page');
        Look := TJson.CreateObject;
        try
          if Wanted('format') <> nil then
          begin
            if not FormatSize(TextOf(Wanted('format')), W, H) then
              BadTemplate('invalid template page format');
            Look.Put('format', Wanted('format').Clone);
          end;
          if Wanted('width') <> nil then
            Look.Put('width', Wanted('width').Clone);
          if Wanted('height') <> nil then
            Look.Put('height', Wanted('height').Clone);
          if Wanted('background') <> nil then
            Look.Put('background', Wanted('background').Clone);
          Y := 0;
          if OnCurrent then
          begin
            Page := FindPage(Result, ActivePage);
            if Page = nil then
              Page := BoardPages(Result)[0];
            Any := False;
            for J := 0 to BoardObjects(Result).Count - 1 do
              if TextIn(BoardObjects(Result)[J], 'pageId') = TextIn(Page, 'id') then
              begin
                Any := True;
                Y := Max(Y, FrameOf(BoardObjects(Result)[J]).Bottom);
              end;
            if not Any then
            begin
              if IsText(Given.Find('title')) then
                Page.Put('title', TextIn(Given, 'title'));
              if Look.Find('format') = nil then
              begin
                Look.Put('width', NumberOf(Look, 'width', NumberOf(Page, 'width')));
                Look.Put('height', NumberOf(Look, 'height', NumberOf(Page, 'height')));
              end;
              SetPageLook(Result, Page, Look, TextIn(Look, 'format', TextIn(Page, 'format')));
            end;
            if Y > 0 then
              Y := Y + DefaultPadding
            else
              Y := DefaultPadding;
          end
          else
          begin
            Look.Put('title', TextIn(Given, 'title'));
            Report := Default(TBoardStep);
            AddPage(Result, Look, Builder.FIds, Report);
            Page := FindPage(Result, Report.Created);
            if NewPage = '' then
              NewPage := Report.Created;
            Y := DefaultPadding;
          end;
        finally
          Look.Free;
        end;
        Builder.FPage := TextIn(Page, 'id');
        Builder.FLast := LastKey(Result, Builder.FPage);
        W := Max(NumberOf(Page, 'width') - DefaultPadding * 2, 320);
        H := Max(NumberOf(Page, 'height') - DefaultPadding * 2, 240);
        for J := 0 to Blocks.Count - 1 do
        begin
          Builder.Layout(Blocks[J], BoardRect(DefaultPadding, Y, W, H), UsedW, UsedH);
          if Flows(Blocks[J]) then
            Y := Y + UsedH + DefaultGap;
        end;
        Builder.EmitConnectors;
      end;
      try
        ValidateBoard(Result);
      except
        on E: EBoardError do
          BadTemplate(E.Message);
      end;
    except
      Result.Free;
      raise;
    end;
  finally
    for I := 0 to High(Ready) do
      Ready[I].Free;
    Seen.Free;
    Builder.Free;
  end;
end;

end.
