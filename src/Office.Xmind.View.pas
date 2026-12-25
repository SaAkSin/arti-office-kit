{ The view of a sheet: what is shown and edited, as a fresh tree with the same names and in
  the same order as that of the original (view.ts, line-style.ts and text-style.ts of
  packages/xmind-engine). What is not in it stays in the source tree.

  A file can hold anything, so every reader takes a shape that it does not expect as
  "not there". }
unit Office.Xmind.View;

{$mode delphi}{$H+}

interface

uses
  Office.Json, Office.Xmind.Types;

const
  { Pairs of names: the one in the view, and the one in the file }
  TopicStyleNames: array[0..17] of string = ('color', 'fo:color', 'fill', 'svg:fill',
    'fontWeight', 'fo:font-weight', 'fontSize', 'fo:font-size', 'fontFamily', 'fo:font-family',
    'fontStyle', 'fo:font-style', 'textDecoration', 'fo:text-decoration', 'textAlign',
    'fo:text-align', 'textTransform', 'fo:text-transform');
  RunStyleNames: array[0..11] of string = ('color', 'fo:color', 'fontWeight',
    'fo:font-weight', 'fontSize', 'fo:font-size', 'fontFamily', 'fo:font-family', 'fontStyle',
    'fo:font-style', 'textDecoration', 'fo:text-decoration');
  BranchLineNames: array[0..7] of string = ('shape', 'line-class', 'width', 'line-width',
    'color', 'line-color', 'pattern', 'line-pattern');
  RelationshipStyleNames: array[0..11] of string = ('shape', 'shape-class', 'begin',
    'arrow-begin-class', 'end', 'arrow-end-class', 'color', 'line-color', 'width',
    'line-width', 'pattern', 'line-pattern');
  SummaryStyleNames: array[0..1] of string = ('shape', 'shape-class');
  BoundaryStyleNames: array[0..9] of string = ('shape', 'shape-class', 'color', 'line-color',
    'width', 'line-width', 'pattern', 'line-pattern', 'fill', 'svg:fill');

  BranchLinePrefix = 'org.xmind.branchConnection.';
  RelationshipShapePrefix = 'org.xmind.relationshipShape.';
  ArrowShapePrefix = 'org.xmind.arrowShape.';
  SummaryShapePrefix = 'org.xmind.summaryShape.';
  BoundaryShapePrefix = 'org.xmind.boundaryShape.';

  { A title that is cut finer than this is shown plain. }
  MaxTitleRuns = 500;

{ The caller frees the view. }
function SheetToView(Sheet: TJson; Index: Integer): TJson;

{ The values of a style that are text, by the names of the view }
function StyleValues(Style: TJson; const Names: array of string): TJson;
{ The word of a shape after its prefix, or '' }
function ClassWord(const Value, Prefix: string): string;
{ The summary topic with this id, or nil }
function FindSummaryTopic(Topic: TJson; const Id: string): TJson;
{ Whether parts of the title are shown with a format of their own }
function HasTitleRuns(Topic: TJson): Boolean;

implementation

uses
  Classes, Math;

function StyleValues(Style: TJson; const Names: array of string): TJson;
var
  Properties, Value: TJson;
  I: Integer;
begin
  Result := TJson.CreateObject;
  Properties := Member(Style, 'properties');
  I := 0;
  while I < High(Names) do
  begin
    Value := Member(Properties, Names[I + 1]);
    if IsText(Value) then
      Result.Put(Names[I], Value.AsString);
    Inc(I, 2);
  end;
end;

function ClassWord(const Value, Prefix: string): string;
begin
  Result := '';
  if Copy(Value, 1, Length(Prefix)) = Prefix then
    Result := Copy(Value, Length(Prefix) + 1, MaxInt);
end;

function FindSummaryTopic(Topic: TJson; const Id: string): TJson;
var
  List: TJson;
  I: Integer;
begin
  List := ChildList(Topic, 'summary');
  if List <> nil then
    for I := 0 to List.Count - 1 do
      if TopicId(List[I]) = Id then Exit(List[I]);
  Result := nil;
end;

{ Puts a table into a record only when it holds something }
procedure PutFilled(Target: TJson; const Key: string; Table: TJson);
begin
  if Table.Count > 0 then
    Target.Put(Key, Table)
  else
    Table.Free;
end;

function TextsOf(List: TJson): TJson;
var
  I: Integer;
begin
  Result := TJson.CreateArray;
  if IsList(List) then
    for I := 0 to List.Count - 1 do
      if IsText(List[I]) then
        Result.Add(List[I].Clone);
end;

function MarkersOf(List: TJson): TJson;
var
  I: Integer;
begin
  Result := TJson.CreateArray;
  if IsList(List) then
    for I := 0 to List.Count - 1 do
      if IsText(Member(List[I], 'markerId')) then
        Result.Add(Member(List[I], 'markerId').Clone);
end;

function IsFinite(Value: TJson): Boolean;
begin
  Result := IsNumber(Value) and not IsInfinite(Value.AsNumber) and not IsNan(Value.AsNumber);
end;

function NumberOrNull(Value: TJson): TJson;
begin
  if IsFinite(Value) then
    Result := Value.Clone
  else
    Result := TJson.CreateNull;
end;

function ImageOf(Image: TJson): TJson;
var
  Source: string;
begin
  Source := TextOf(Member(Image, 'src'));
  if Source = '' then Exit(TJson.CreateNull);
  Result := TJson.CreateObject;
  Result.Put('src', Source);
  if Copy(Source, 1, 4) = 'xap:' then
    Result.Put('entryName', Copy(Source, 5, MaxInt))
  else
    Result.Put('entryName', TJson.CreateNull);
  Result.Put('width', NumberOrNull(Member(Image, 'width')));
  Result.Put('height', NumberOrNull(Member(Image, 'height')));
end;

{ The parts of a title, or null when they carry no format or do not spell the title }
function RunsOf(Parts: TJson; const Title: string): TJson;
var
  Run, Style: TJson;
  Joined: string;
  Styled, Good: Boolean;
  I, J: Integer;
begin
  if not IsList(Parts) or (Parts.Count = 0) or (Parts.Count > MaxTitleRuns) then
    Exit(TJson.CreateNull);
  Result := TJson.CreateArray;
  Joined := '';
  Styled := False;
  Good := True;
  for I := 0 to Parts.Count - 1 do
  begin
    if not IsText(Member(Parts[I], 'text')) then
    begin
      Good := False;
      Break;
    end;
    Run := Result.Add(TJson.CreateObject);
    Run.Put('text', Member(Parts[I], 'text').AsString);
    Joined := JoinText(Joined, Member(Parts[I], 'text').AsString);
    Style := TJson.CreateObject;
    Run.Put('style', Style);
    for J := 0 to High(RunStyleNames) div 2 do
      if IsText(Parts[I].Find(RunStyleNames[J * 2 + 1])) then
        Style.Put(RunStyleNames[J * 2], Parts[I].Find(RunStyleNames[J * 2 + 1]).AsString);
    if Style.Count > 0 then
      Styled := True;
  end;
  if Good and Styled and (Joined = Title) then Exit;
  Result.Free;
  Result := TJson.CreateNull;
end;

function HasTitleRuns(Topic: TJson): Boolean;
var
  Runs: TJson;
begin
  Runs := RunsOf(Topic.Find('attributedTitle'), TextOf(Topic.Find('title')));
  Result := IsList(Runs);
  Runs.Free;
end;

function SummariesOf(Topic: TJson; Shown: TStringList): TJson;
var
  List, Item, SummaryTopic, Summary: TJson;
  I, First, Last: Integer;
begin
  Result := TJson.CreateArray;
  List := Topic.Find('summaries');
  if not IsList(List) then Exit;
  for I := 0 to List.Count - 1 do
  begin
    Item := List[I];
    if not IsText(Member(Item, 'id')) or not IsText(Member(Item, 'topicId')) then Continue;
    if not ParseRange(Item.Find('range'), First, Last) or (Last >= AttachedCount(Topic)) then
      Continue;
    SummaryTopic := FindSummaryTopic(Topic, Item.Find('topicId').AsString);
    if SummaryTopic = nil then Continue;
    Summary := Result.Add(TJson.CreateObject);
    Summary.Put('id', Item.Find('id').AsString);
    Summary.Put('topicId', Item.Find('topicId').AsString);
    Summary.Put('title', TextOf(SummaryTopic.Find('title')));
    Summary.Put('start', First);
    Summary.Put('end', Last);
    PutFilled(Summary, 'style', StyleValues(Item.Find('style'), SummaryStyleNames));
    Shown.Add(Item.Find('topicId').AsString);
  end;
end;

function TopicToView(Topic: TJson; Shown: TStringList): TJson;
var
  Text: string;
  Children, List, Summaries: TJson;
  I: Integer;
begin
  Shown.Add(TopicId(Topic));
  Result := TJson.CreateObject;
  Summaries := SummariesOf(Topic, Shown);
  Result.Put('id', TopicId(Topic));
  Result.Put('title', TextOf(Topic.Find('title')));
  Result.Put('folded', TextOf(Topic.Find('branch')) = 'folded');
  Result.Put('labels', TextsOf(Topic.Find('labels')));
  if NoteText(Topic.Find('notes'), Text) then
    Result.Put('note', Text)
  else
    Result.Put('note', TJson.CreateNull);
  Text := TextOf(Topic.Find('href'));
  if IsShownLink(Text) then
    Result.Put('link', Text)
  else
    Result.Put('link', TJson.CreateNull);
  Result.Put('image', ImageOf(Topic.Find('image')));
  if TopicWidth(Topic) > 0 then
    Result.Put('width', TopicWidth(Topic));
  Result.Put('markers', MarkersOf(Topic.Find('markers')));
  Result.Put('style', StyleValues(Topic.Find('style'), TopicStyleNames));
  PutFilled(Result, 'line', StyleValues(Topic.Find('style'), BranchLineNames));
  Result.Put('titleRuns', RunsOf(Topic.Find('attributedTitle'), TextOf(Topic.Find('title'))));
  Result.Put('summaries', Summaries);
  Children := TJson.CreateArray;
  Result.Put('children', Children);
  List := Attached(Topic);
  if List <> nil then
    for I := 0 to List.Count - 1 do
      Children.Add(TopicToView(List[I], Shown));
end;

{ The boundaries on a topic and below it. Of those with the same id the first is shown. }
procedure AddBoundaries(Topic, Target: TJson; Ids: TStringList);
var
  List, Item, Boundary, Range: TJson;
  Id: string;
  I, First, Last: Integer;
begin
  List := Topic.Find('boundaries');
  if IsList(List) then
    for I := 0 to List.Count - 1 do
    begin
      Item := List[I];
      Id := TextOf(Member(Item, 'id'));
      if Id = '' then Continue;
      if TextOf(Item.Find('range')) = 'master' then
        Range := TJson.CreateString('master')
      else
      begin
        if not ParseRange(Item.Find('range'), First, Last) or (Last >= AttachedCount(Topic)) then
          Continue;
        Range := TJson.CreateObject;
        Range.Put('start', First);
        Range.Put('end', Last);
      end;
      if Ids.IndexOf(Id) >= 0 then
      begin
        Range.Free;
        Continue;
      end;
      Ids.Add(Id);
      Boundary := Target.Add(TJson.CreateObject);
      Boundary.Put('id', Id);
      Boundary.Put('topicId', TopicId(Topic));
      Boundary.Put('range', Range);
      Boundary.Put('title', TextOf(Item.Find('title')));
      Boundary.Put('style', StyleValues(Item.Find('style'), BoundaryStyleNames));
    end;
  List := Attached(Topic);
  if List <> nil then
    for I := 0 to List.Count - 1 do
      AddBoundaries(List[I], Target, Ids);
end;

function PointOf(Point: TJson): TJson;
begin
  if not IsFinite(Member(Point, 'x')) or not IsFinite(Member(Point, 'y')) then Exit(nil);
  Result := TJson.CreateObject;
  Result.Put('x', Point.Find('x').Clone);
  Result.Put('y', Point.Find('y').Clone);
end;

function RelationshipsOf(List: TJson; Shown: TStringList): TJson;
var
  Item, Line, Curve, First, Second: TJson;
  I: Integer;
begin
  Result := TJson.CreateArray;
  if not IsList(List) then Exit;
  for I := 0 to List.Count - 1 do
  begin
    Item := List[I];
    if not IsText(Member(Item, 'id')) or not IsText(Member(Item, 'end1Id')) or
      not IsText(Member(Item, 'end2Id')) then Continue;
    if (Shown.IndexOf(Item.Find('end1Id').AsString) < 0) or
      (Shown.IndexOf(Item.Find('end2Id').AsString) < 0) then Continue;
    Line := Result.Add(TJson.CreateObject);
    Line.Put('id', Item.Find('id').AsString);
    Line.Put('fromId', Item.Find('end1Id').AsString);
    Line.Put('toId', Item.Find('end2Id').AsString);
    Line.Put('title', TextOf(Item.Find('title')));
    PutFilled(Line, 'style', StyleValues(Item.Find('style'), RelationshipStyleNames));
    First := PointOf(Member(Item.Find('controlPoints'), '0'));
    Second := PointOf(Member(Item.Find('controlPoints'), '1'));
    if (First <> nil) and (Second <> nil) then
    begin
      Curve := TJson.CreateObject;
      Curve.Put('from', First);
      Curve.Put('to', Second);
      Line.Put('curve', Curve);
    end
    else
    begin
      First.Free;
      Second.Free;
    end;
  end;
end;

function NewIdList: TStringList;
begin
  Result := TStringList.Create;
  Result.CaseSensitive := True;
  Result.UseLocale := False;
  Result.Sorted := True;
  Result.Duplicates := dupIgnore;
end;

function SheetToView(Sheet: TJson; Index: Integer): TJson;
var
  Shown, Ids: TStringList;
  Root, View, Boundaries: TJson;
  Exact: Boolean;
begin
  Shown := NewIdList;
  Ids := NewIdList;
  Result := TJson.CreateObject;
  try
    Root := Sheet.Find('rootTopic');
    View := TopicToView(Root, Shown);
    Boundaries := TJson.CreateArray;
    AddBoundaries(Root, Boundaries, Ids);
    Result.Put('index', Index);
    if IsText(Sheet.Find('id')) then
      Result.Put('id', Sheet.Find('id').AsString)
    else
      Result.Put('id', TJson.CreateNull);
    Result.Put('title', TextOf(Sheet.Find('title')));
    Result.Put('layout', MapLayoutNames[LayoutFromStructureClass(Root.Find('structureClass'),
      Exact)]);
    Result.Put('layoutExact', Exact);
    Result.Put('root', View);
    Result.Put('relationships', RelationshipsOf(Sheet.Find('relationships'), Shown));
    Result.Put('boundaries', Boundaries);
  finally
    Ids.Free;
    Shown.Free;
  end;
end;

end.
