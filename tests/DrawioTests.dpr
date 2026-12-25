{ The tests of the engine for diagrams. The golden cases hold what the original engine reads and
  saves: see golden-drawio.ts. Run with run.sh. }
program DrawioTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Office.Json, Office.Numbers, Office.ZipArchive, Office.Drawio.Xml,
  Office.Drawio.Style, Office.Drawio.Document;

const
  Reasons: array[TDiagramProblem] of string = ('unsupported', 'no_original', 'corrupt_image',
    'not_xml', 'decompress_failed', 'no_diagram');
  Kinds: array[TCellKind] of string = ('other', 'vertex', 'edge');

var
  Checks, Failures: Integer;

procedure Check(const What, Wanted, Got: string);
var
  At: Integer;
begin
  Inc(Checks);
  if Wanted = Got then Exit;
  Inc(Failures);
  if Failures > 12 then Exit;
  At := 1;
  while (At <= Length(Wanted)) and (At <= Length(Got)) and (Wanted[At] = Got[At]) do
    Inc(At);
  WriteLn('FAILED ', What, ' at ', At);
  WriteLn('  wanted ', QuoteJson(Copy(Wanted, At - 60, 160)));
  WriteLn('  got    ', QuoteJson(Copy(Got, At - 60, 160)));
end;

procedure Expect(const What: string; Value: Boolean);
begin
  Check(What, 'True', BoolToStr(Value, True));
end;

{ The same XML can be packed in more than one way. }
function Unpacked(const Xml: string): string;
var
  At, Ends: Integer;
  Inside: string;
begin
  Result := Xml;
  At := Pos('<diagram', Result);
  while At > 0 do
  begin
    At := Pos('>', Result, At) + 1;
    Ends := Pos('<', Result, At);
    Inside := Copy(Result, At, Ends - At);
    if Trim(Inside) <> '' then
      Result := Copy(Result, 1, At - 1) + UnpackPage(Inside) + Copy(Result, Ends, MaxInt);
    At := Pos('<diagram', Result, At);
  end;
end;

function Describe(Cell: TDiagramCell): string;
begin
  Result := Cell.Id + '|' + Cell.Parent + '|' + Kinds[Cell.Kind] + '|' + Cell.Source + '|' +
    Cell.Target + '|';
  if Cell.Kind = ckVertex then
    Result := Result + DoubleToJsonText(Cell.X) + ',' + DoubleToJsonText(Cell.Y) + ',' +
      DoubleToJsonText(Cell.Width) + ',' + DoubleToJsonText(Cell.Height);
  Result := Result + '|';
  if Cell.Kind <> ckOther then
    Result := Result + ShapeName(Cell.Style);
  Result := Result + '|' + Cell.Text;
end;

procedure GoToPage(Document: TDiagramDocument; const Id: string);
var
  I: Integer;
begin
  for I := 0 to Document.PageCount - 1 do
    if Document[I].Id = Id then
      Document.PageIndex := I;
  if Document.Page.Id <> Id then
    raise Exception.Create('no page ' + Id);
end;

procedure Apply(Document: TDiagramDocument; Change: TJson);
var
  Kind, Id: string;
  Cell, Box: TJson;
  Ids: TCellIds;
  I: Integer;
  Old: TDiagramCell;

  function Number(const Name: string; Old: Double): Double;
  begin
    Result := Old;
    if Box.Find(Name) <> nil then
      Result := Box.Find(Name).AsNumber;
  end;

  function TextAt(const Name: string): string;
  begin
    Result := '';
    if Cell.Find(Name) <> nil then
      Result := Cell.Find(Name).AsString;
  end;

begin
  Kind := Change.Find('kind').AsString;
  if Kind = 'add_page' then
  begin
    I := Document.AddPage(Change.Find('name').AsString);
    Check('the id of a new page', Change.Find('id').AsString, Document[I].Id);
    Exit;
  end;
  GoToPage(Document, Change.Find('page').AsString);
  if Kind = 'rename_page' then
    Document.RenamePage(Document.PageIndex, Change.Find('name').AsString)
  else if Kind = 'remove_page' then
    Document.RemovePage(Document.PageIndex)
  else if Kind = 'remove_cells' then
  begin
    for I := 0 to Change.Find('ids').Count - 1 do
      AddId(Ids, Change.Find('ids')[I].AsString);
    Document.RemoveCells(Ids);
  end
  else if Kind = 'update_cell' then
  begin
    Id := Change.Find('id').AsString;
    if Change.Find('value') <> nil then
      Document.SetValue(Id, Change.Find('value').AsString);
    if Change.Find('style') <> nil then
      Document.SetStyle(Id, Change.Find('style').AsString);
    Box := Change.Find('geometry');
    if Box <> nil then
    begin
      Old := Document.Page.Find(Id);
      if Old = nil then
        raise Exception.Create('no cell ' + Id);
      Document.SetBox(Id, Number('x', Old.X), Number('y', Old.Y), Number('width', Old.Width),
        Number('height', Old.Height));
    end;
  end
  else
  begin
    Cell := Change.Find('cell');
    { The root and the layer of an empty page come one after the other. }
    if Cell.Find('kind').AsString = 'other' then
    begin
      if Document.Page.Count = 0 then
        Document.NeedLayer;
      Id := TextAt('id');
      Expect('a layer', Document.Page.Find(Id) <> nil);
    end
    else if Cell.Find('kind').AsString = 'edge' then
      Id := Document.AddEdge(TextAt('parent'), TextAt('value'), TextAt('style'),
        TextAt('source'), TextAt('target'))
    else
    begin
      Box := Cell.Find('geometry');
      Id := Document.AddVertex(TextAt('parent'), TextAt('value'), TextAt('style'),
        Number('x', 0), Number('y', 0), Number('width', 0), Number('height', 0));
    end;
    Check('the id of a new cell', TextAt('id'), Id);
  end;
end;

procedure RunGolden(const FileName: string);
var
  Lines: TStringList;
  Test, Pages: TJson;
  Document: TDiagramDocument;
  Data: TBytes;
  Before: string;
  I, J, K: Integer;
  Name: string;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(FileName);
    for I := 0 to Lines.Count - 1 do
    begin
      if Lines[I] = '' then Continue;
      Test := TJson.Parse(Lines[I]);
      Document := nil;
      try
        Name := IntToStr(I + 1);
        DecodeBase64(Test.Find('data').AsString, Data);
        try
          Document := TDiagramDocument.CreateFrom(Test.Find('name').AsString, Data);
        except
          on E: EDiagramFile do
          begin
            if Test.Find('reason') = nil then
              Check('opening ' + Name, '', E.Message)
            else
              Check('the reason ' + Name, Test.Find('reason').AsString, Reasons[E.Problem]);
            Continue;
          end;
        end;
        if Test.Find('reason') <> nil then
        begin
          Check('not opening ' + Name, Test.Find('reason').AsString, 'opened');
          Continue;
        end;
        Pages := Test.Find('pages');
        Check('pages ' + Name, IntToStr(Pages.Count), IntToStr(Document.PageCount));
        for J := 0 to Pages.Count - 1 do
        begin
          Check('page id ' + Name, Pages[J].Find('id').AsString, Document[J].Id);
          Check('page name ' + Name, Pages[J].Find('name').AsString, Document[J].Name);
          Check('cells ' + Name, IntToStr(Pages[J].Find('cells').Count),
            IntToStr(Document[J].Count));
          for K := 0 to Document[J].Count - 1 do
            Check('cell ' + Name, Pages[J].Find('cells')[K].AsString, Describe(Document[J][K]));
        end;
        if Document.Format in [dfDrawio, dfDio] then
          Check('unchanged bytes ' + Name, TextOfBytes(Data), TextOfBytes(Document.ToBytes));
        if Test.Find('changes') = nil then Continue;
        Before := Document.ToXml;
        for J := 0 to Test.Find('changes').Count - 1 do
          Apply(Document, Test.Find('changes')[J]);
        Check('changed file ' + Name, Unpacked(Test.Find('xml').AsString),
          Unpacked(Document.ToXml));
        while Document.CanUndo do
          Document.Undo;
        Check('after undoing ' + Name, Before, Document.ToXml);
        Expect('nothing to save ' + Name, not Document.Modified);
        while Document.CanRedo do
          Document.Redo;
        Check('after redoing ' + Name, Unpacked(Test.Find('xml').AsString),
          Unpacked(Document.ToXml));
      finally
        Document.Free;
        Test.Free;
      end;
    end;
  finally
    Lines.Free;
  end;
end;

procedure TestStyles;
var
  Look: TCellStyle;
begin
  Check('a new key', 'ellipse;a=1;b=2;', WithStyle('ellipse;a=1', 'b', '2'));
  Check('a key in its place', 'a=3;b=2;', WithStyle('a=1;b=2;a=4;', 'a', '3'));
  Check('without a key', 'b=2;', WithStyle('a=1;b=2;a=4;', 'a', ''));
  Look := TCellStyle.Create('ellipse;fillColor=none;strokeWidth=2.50;fontStyle=5', False);
  Expect('no filling', not Look.Has('fillColor'));
  Check('what a word stands for', 'ellipsePerimeter', Look.Text('perimeter'));
  Check('the usual color', 'default', Look.Text('strokeColor'));
  Expect('a number', Look.Number('strokeWidth') = 2.5);
  Look.Free;
  Look := TCellStyle.Create(';html=1', True);
  Expect('without the usual', not Look.Has('endArrow'));
  Look.Free;
end;

procedure TestEditing;
var
  Document: TDiagramDocument;
  A, B, C, Line, Xml: string;
  Ids: TCellIds;
  Cell: TDiagramCell;
begin
  Document := TDiagramDocument.CreateNew('페이지 1');
  A := Document.AddVertex('1', 'A', ShapeKinds[0].Style, 10, 20, 100, 50);
  B := Document.AddVertex('1', 'B', ShapeKinds[2].Style, 210, 20, 100, 50);
  Line := Document.AddEdge('1', '', EdgeStyleText, A, B);
  C := Document.AddVertex(A, 'inside', '', 5, 5, 20, 20);
  Document.SetPoints(Line, [DiagramPoint(150, 80), DiagramPoint(180, 80.5)]);
  Cell := Document.Page.Find(Line);
  Expect('points of a line', (Length(Cell.Points) = 2) and (Cell.Points[1].Y = 80.5));
  Document.SetPoints(Line, nil);
  Expect('no points', Document.Page.Find(Line).Points = nil);
  Document.SetEnd(Line, False, 400, 300);
  Cell := Document.Page.Find(Line);
  Expect('a free end', (Cell.Target = '') and Cell.HasTargetPoint and (Cell.TargetPoint.X = 400));
  Document.Connect(Line, False, B);
  Check('a joined end', B, Document.Page.Find(Line).Target);

  SetLength(Ids, 1);
  Ids[0] := A;
  Document.Reorder(A, True);
  Expect('to the front', Document.Page.IndexOf(A) > Document.Page.IndexOf(Line));
  Expect('with what is inside', Document.Page.IndexOf(C) > Document.Page.IndexOf(A));
  Document.Reorder(A, False);
  Expect('to the back', Document.Page.IndexOf(A) < Document.Page.IndexOf(B));

  Xml := Document.CellsToXml([A, B, Line]);
  Ids := Document.PasteXml(Xml, '1', 10, 10);
  Expect('copies', Length(Ids) = 3);
  Expect('new ids', Document.Page.Find(Ids[0]).X = 20);
  Expect('copies of what is inside', Length(Document.Page.ChildrenOf(Ids[0])) = 1);
  Check('a copied line', Ids[0], Document.Page.Find(Ids[2]).Source);
  Document.Undo;
  Expect('all copies undone', Document.Page.Find(Ids[0]) = nil);

  Xml := Document.ToXml;
  Document.BeginEdit;
  Document.SetParent(B, A);
  Document.SetPlace(B, 3, 3);
  Document.EndEdit;
  Check('in another cell', A, Document.Page.Find(B).Parent);
  Ids := nil;
  AddId(Ids, A);
  Document.RemoveCells(Ids);
  Expect('gone with what is inside', (Document.Page.Find(B) = nil) and
    (Document.Page.Find(C) = nil));
  Check('a line without a cell', '', Document.Page.Find(Line).Source);
  Document.Undo;
  Document.Undo;
  Check('as before', Xml, Document.ToXml);

  Document.BeginEdit;
  Document.RemoveCells(Ids);
  Document.CancelEdit;
  Check('an edit that was left', Xml, Document.ToXml);

  Document.DuplicatePage('둘째');
  Expect('two pages', (Document.PageCount = 2) and (Document.PageIndex = 1));
  Expect('with the same cells', Document.Page.Find(A) <> nil);
  Document.SetValue(A, 'changed');
  Check('the first stays', 'A', Document[0].Find(A).Value);
  Document.RemovePage(0);
  Expect('one page', Document.PageCount = 1);
  Document.RemovePage(0);
  Expect('the last page stays', Document.PageCount = 1);
  Document.SetModelAttribute('background', '#ffffff');
  Expect('a background', Pos('background="#ffffff"', Document.ToXml) > 0);
  Document.MarkSaved;
  Expect('saved', not Document.Modified);
  Document.Undo;
  Expect('changed after saving', Document.Modified);
  Expect('no diagram', Document.PasteXml('hello', '1', 0, 0) = nil);
  Expect('broken XML', Document.PasteXml('<mxGraphModel>', '1', 0, 0) = nil);
  Document.Free;
end;

procedure TestPictures;
var
  Document, Again: TDiagramDocument;
  Png: TBytes;
  Xml: string;
const
  { The head, whose size is 13, and the end }
  Empty = #$89'PNG'#13#10#26#10#0#0#0#13'IHDR'#0#0#0#1#0#0#0#1#8#0#0#0#0#$3A#$7E#$9B#$55 +
    #0#0#0#0'IEND'#$AE#$42#$60#$82;
begin
  Document := TDiagramDocument.CreateNew('쪽 & 1');
  Document.AddVertex('1', '한글', '', 1, 2, 3, 4);
  Xml := Document.ToXml;
  Png := PutIntoPng(BytesOfText(Empty), Xml);
  Again := TDiagramDocument.CreateFrom('a.drawio.png', Png);
  Check('out of a picture', Xml, Again.ToXml);
  Again.Free;
  Document.Free;
end;

begin
  RunGolden(ParamStr(1));
  TestStyles;
  TestEditing;
  TestPictures;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
