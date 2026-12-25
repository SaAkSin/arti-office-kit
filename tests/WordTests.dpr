{ The tests of the engine for Word documents. The golden cases hold what the original engine
  reads: see golden-word.ts. Run with run.sh. With a folder as the second parameter, the documents
  that the tests change are written there. }
program WordTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Office.Json, Office.ZipArchive, Office.Drawio.Xml, Office.Word.Types,
  Office.Word.Styles, Office.Word.Numbering, Office.Word.Package, Office.Word.Content,
  Office.Word.Document, Office.Word.Tables;

var
  Checks, Failures: Integer;
  Root, OutFolder: string;

procedure Check(const What, Wanted, Got: string);
begin
  Inc(Checks);
  if Wanted = Got then Exit;
  Inc(Failures);
  if Failures > 2500 then Exit;
  WriteLn('FAILED ', What);
  WriteLn('  wanted ', QuoteJson(Copy(Wanted, 1, 300)));
  WriteLn('  got    ', QuoteJson(Copy(Got, 1, 300)));
end;

procedure Expect(const What: string; Value: Boolean);
begin
  Check(What, 'True', BoolToStr(Value, True));
end;

function ReadBytes(const Name: string): TBytes;
var
  Stream: TMemoryStream;
begin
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

procedure WriteBytes(const Name: string; const Data: TBytes);
var
  Stream: TMemoryStream;
begin
  if OutFolder = '' then Exit;
  Stream := TMemoryStream.Create;
  try
    if Data <> nil then
      Stream.WriteBuffer(Data[0], Length(Data));
    Stream.SaveToFile(OutFolder + '/' + Name);
  finally
    Stream.Free;
  end;
end;

function Digits(const Flags: array of Boolean): string;
var
  Flag: Boolean;
begin
  Result := '';
  for Flag in Flags do
    Result := Result + Chr(Ord('0') + Ord(Flag));
end;

function DescribePara(Document: TWordDocument; Index: Integer): string;
const
  Aligns: array[TWordAlign] of string = ('', 'left', 'center', 'right', 'justify',
    'distribute');
  Rules: array[TWordLineRule] of string = ('x', '+', '=');
var
  Look: TWordParaResult;
  Height, Stops: string;
  Tab: TWordTab;
begin
  Look := Document.ParaLook(Document.Body, Index);
  ResolveCharIndents(Look.Look, 210, 200);
  Height := '-';
  if wpLine in Look.Look.Given then
    Height := IntToStr(Look.Look.Line) + Rules[Look.Look.LineRule];
  Stops := '';
  for Tab in Look.Look.Tabs do
  begin
    if Stops <> '' then
      Stops := Stops + ',';
    Stops := Stops + IntToStr(Tab.Pos);
  end;
  with Look.Look do
    Result := Aligns[Look.Align] + '|' + IntToStr(Left) + '|' + IntToStr(Right) + '|' +
      IntToStr(First) + '|' + IntToStr(Look.SpaceBefore) + '|' + IntToStr(Look.SpaceAfter) + '|' +
      Height + '|' + Digits([wpKeepNext in IsOn, wpKeepLines in IsOn, wpPageBreak in IsOn,
      wpWidow in IsOn, wpContextual in IsOn, wpWordWrap in IsOn, wpBidi in IsOn]) + '|' +
      UpperCase(Shading) + '|' + Stops;
end;

function DescribeRun(Document: TWordDocument; Index: Integer; Run: TXmlNode): string;
const
  CapsNames: array[TWordCaps] of string = ('none', 'all', 'small');
  Verticals: array[TWordVertical] of string = ('', 'superscript', 'subscript');
var
  Look: TWordRunResult;
begin
  Look := Document.Styles.ResolveRun(Run.Child('w:rPr'),
    Document.ParaLook(Document.Body, Index),
    Document.TablePlace(Document.Body.CellOf(Index)));
  with Look.Look do
    Result := IntToStr(Size) + '|' + Digits([wrBold in IsOn, wrItalic in IsOn, HasUnderline,
      wrStrike in IsOn, wrVanish in IsOn]) + '|' + CapsNames[Caps] + '|' + IntToStr(Spacing) + '|' +
      Verticals[Vertical] + '|' + UpperCase(Color) + '|' + UpperCase(Shading) + '|' + Ascii +
      '|' + EastAsia;
end;

procedure CollectRuns(Node: TXmlNode; List: TList);
var
  Item: TXmlNode;
begin
  for Item in Node.Items do
    if Item.Name = 'w:r' then
      List.Add(Item)
    else if (Item.Name = 'w:hyperlink') or (Item.Name = 'w:ins') or (Item.Name = 'w:del') or
      (Item.Name = 'w:smartTag') then
      CollectRuns(Item, List);
end;

procedure RunDocument(const Op, Input: string; Wanted: TJson);
var
  Bytes: TBytes;
  Document: TWordDocument;
  Runs: TList;
  Index, Item: Integer;
  Line, Marker: TJson;
  Look: TWordMarker;
  What, Text: string;
begin
  if Op = 'file' then
  begin
    What := Input;
    Bytes := ReadBytes(Root + '/' + Input);
  end
  else
  begin
    What := 'document';
    DecodeBase64(Input, Bytes);
  end;
  Runs := TList.Create;
  Document := nil;
  try
    try
      Document := TWordDocument.Create(Bytes);
    except
      on E: Exception do
      begin
        Check(What, '', E.ClassName + ': ' + E.Message);
        Exit;
      end;
    end;
    Check(What + ': paragraphs', IntToStr(Wanted.Count), IntToStr(Document.Body.Count));
    if Wanted.Count <> Document.Body.Count then Exit;
    for Index := 0 to Wanted.Count - 1 do
    begin
      Line := Wanted[Index];
      What := Copy(Input, 1, 90) + ' paragraph ' + IntToStr(Index);
      Check(What, TextOf(Line.Find('para')), DescribePara(Document, Index));
      Marker := Line.Find('marker');
      Look := Document.Marker(Document.Body, Index);
      Text := '(none)';
      if Look.Given then
        Text := Look.Text;
      Check(What + ' marker', TextOf(Marker, '(none)'), Text);
      Runs.Clear;
      CollectRuns(Document.Body.Paras[Index].Node, Runs);
      Check(What + ' runs', IntToStr(Line.Find('runs').Count), IntToStr(Runs.Count));
      if Line.Find('runs').Count = Runs.Count then
        for Item := 0 to Runs.Count - 1 do
          Check(What + ' run ' + IntToStr(Item), TextOf(Line.Find('runs')[Item]),
            DescribeRun(Document, Index, TXmlNode(Runs[Item])));
    end;
    Expect(What + ': saved as it was', SameBytes(Bytes, Document.Save));
  finally
    Document.Free;
    Runs.Free;
  end;
end;

procedure RunGolden(const Name: string);
var
  Lines: TStringList;
  Line, Op: string;
  Item, Input: TJson;
  Theme: TWordTheme;
  Pool: TXmlPool;
begin
  Lines := TStringList.Create;
  Pool := TXmlPool.Create;
  Theme := TWordTheme.Create(nil, nil);
  try
    Lines.LoadFromFile(Name);
    for Line in Lines do
    begin
      Item := TJson.Parse(Line);
      try
        Op := TextOf(Item.Find('op'));
        Input := Item.Find('in');
        if Op = 'number' then
          Check('number ' + Input.ToText, TextOf(Item.Find('out')),
            FormatWordNumber(Round(Input[1].AsNumber), Input[0].AsString))
        else if Op = 'color' then
          Check('color ' + Input.ToText, UpperCase(TextOf(Item.Find('out'))),
            UpperCase(Theme.Color(Input[0].AsString, Input[1].AsString, Input[2].AsString)))
        else if Op = 'shade' then
          Check('shade ' + Input.ToText, UpperCase(TextOf(Item.Find('out'))),
            UpperCase(Theme.Fill(Pool.Parse('<w:shd ' + Input.AsString + '/>'))))
        else
          RunDocument(Op, Input.AsString, Item.Find('out'));
      finally
        Item.Free;
      end;
    end;
  finally
    Theme.Free;
    Pool.Free;
    Lines.Free;
  end;
end;

{ The text of the body: paragraphs with a stroke between them, and * for what is no letter }
function BodyText(Document: TWordDocument): string;
var
  Index: Integer;
begin
  Result := '';
  for Index := 0 to Document.Body.Count - 1 do
  begin
    if Index > 0 then
      Result := Result + '/';
    Result := Result + StringReplace(Document.Body.Text(Index), ObjectSign, '*', [rfReplaceAll]);
  end;
end;

function BodyXml(Document: TWordDocument): string;
begin
  Result := Document.Package.Root(Document.Package.MainName).Write;
end;

procedure SelectRange(Document: TWordDocument; Para, Offset, EndPara, EndOffset: Integer);
begin
  Document.Select(WordPlace(Para, Offset), WordPlace(EndPara, EndOffset));
end;

procedure PutCaret(Document: TWordDocument; Para, Offset: Integer);
begin
  SelectRange(Document, Para, Offset, Para, Offset);
end;

function Holds(const Part, Text: string): Boolean;
begin
  Result := Pos(Part, Text) > 0;
end;

procedure CheckPlace(const What: string; Document: TWordDocument; Para, Offset: Integer);
begin
  Check(What, IntToStr(Para) + ':' + IntToStr(Offset),
    IntToStr(Document.Caret.Para) + ':' + IntToStr(Document.Caret.Offset));
end;

{ What is saved must read the same. }
{ What the document in memory shows. The text that is written comes from the changed nodes only,
  so that a change nobody marked is seen here and not in the file. }
function LooksOf(Document: TWordDocument): string;
var
  Index: Integer;
  Look: TWordParaResult;
  Cell: TWordCell;
begin
  Result := '';
  for Index := 0 to Document.Body.Count - 1 do
  begin
    Look := Document.ParaLook(Document.Body, Index);
    Result := Result + Format('%d %d %d %s', [Ord(Look.Look.Align), Look.Look.Left,
      Look.Look.First, Document.Marker(Document.Body, Index).Text]);
    Cell := Document.Body.CellOf(Index);
    if Cell <> nil then
      Result := Result + ' ' + ValOf(Cell.Properties, 'w:vAlign') + ' ' +
        ValOf(Cell.Table.Rows[Cell.Row].Properties, 'w:trHeight');
    Result := Result + '/';
  end;
end;

procedure CheckSaved(const Name: string; Document: TWordDocument);
var
  Again: TWordDocument;
  Bytes: TBytes;
begin
  Bytes := Document.Save;
  WriteBytes(Name + '.docx', Bytes);
  Again := TWordDocument.Create(Bytes);
  try
    Check(Name + ' read again', BodyXml(Document), BodyXml(Again));
    Check(Name + ' looks the same', LooksOf(Document), LooksOf(Again));
  finally
    Again.Free;
  end;
end;

procedure TestTyping;
var
  Document: TWordDocument;
  Before: string;
begin
  Document := TWordDocument.CreateNew;
  try
    Check('a new document', '', BodyText(Document));
    Expect('not changed', not Document.Modified);
    Before := BodyXml(Document);
    Document.InsertText('안');
    Document.InsertText('녕');
    Document.InsertText('하세요');
    Check('typed', '안녕하세요', BodyText(Document));
    CheckPlace('behind the text', Document, 0, 15);
    Document.Undo;
    Check('typing is one step', '', BodyText(Document));
    Check('as before', Before, BodyXml(Document));
    Expect('not changed again', not Document.Modified);
    Document.Redo;
    Check('again', '안녕하세요', BodyText(Document));
    Document.SplitParagraph;
    Document.InsertText('둘째 줄');
    Check('two paragraphs', '안녕하세요/둘째 줄', BodyText(Document));
    Document.InsertText(#10'셋째'#9'탭'#10);
    Check('lines become paragraphs', '안녕하세요/둘째 줄/셋째'#9'탭/', BodyText(Document));
    Document.DeleteBack;
    CheckPlace('joined', Document, 2, 10);
    Document.DeleteBack;
    Check('one letter less', '안녕하세요/둘째 줄/셋째'#9, BodyText(Document));
    Document.DeleteBack(True);
    PutCaret(Document, 0, 15);
    Document.DeleteForward;
    Check('joined with the next', '안녕하세요둘째 줄', Document.Body.Text(0));
    SelectRange(Document, 0, 3, 0, 9);
    Document.InsertText('X');
    Check('typed over', '안X세요둘째 줄', Document.Body.Text(0));
    PutCaret(Document, 0, 4);
    Document.InsertBreak('line');
    Document.InsertBreak('page');
    Check('breaks', '안X'#10#12'/세요둘째 줄/', BodyText(Document));
    CheckSaved('typing', Document);
    while Document.CanUndo do
      Document.Undo;
    Check('all taken back', Before, BodyXml(Document));
  finally
    Document.Free;
  end;
end;

procedure TestFormat;
var
  Document: TWordDocument;
  Look: TWordRunResult;
begin
  Document := TWordDocument.CreateNew;
  try
    Document.InsertText('one two three');
    SelectRange(Document, 0, 4, 0, 7);
    Document.ToggleText(wrBold);
    Check('three pieces', '3', IntToStr(Length(Document.Body.Content(0).Pieces)));
    Expect('bold', Document.CaretLook.Look.Has(wrBold));
    Document.FormatText([SetProp('w:sz', ['w:val', '40']), SetProp('w:color',
      ['w:val', 'FF0000'])]);
    Look := Document.CaretLook;
    Check('its size', '40', IntToStr(Look.Look.Size));
    Check('its color', 'FF0000', Look.Look.Color);
    Expect('the order of the properties', Pos('<w:color', BodyXml(Document)) <
      Pos('<w:sz ', BodyXml(Document)));
    Document.ToggleText(wrBold);
    Expect('no longer bold', not Document.CaretLook.Look.Has(wrBold));
    Document.ClearFormat;
    Check('one size again', IntToStr(Document.Styles.NormalSize),
      IntToStr(Document.CaretLook.Look.Size));

    PutCaret(Document, 0, 13);
    Document.ToggleText(wrItalic);
    Document.InsertText('!');
    Expect('typed in italics', Document.CaretLook.Look.Has(wrItalic));
    SelectRange(Document, 0, 0, 0, 3);
    Expect('the rest is not', not Document.CaretLook.Look.Has(wrItalic));

    Document.SetStyle(Document.EnsureStyle('Heading1'));
    Check('a heading', '1', IntToStr(Document.Styles.HeadingOf(Document.Body.Content(0).PPr)));
    Check('headings', '1', IntToStr(Length(Document.Headings)));
    PutCaret(Document, 0, 14);
    Document.SplitParagraph;
    Check('body text follows a heading', '0',
      IntToStr(Document.Styles.HeadingOf(Document.Body.Content(1).PPr)));
    Document.FormatParas([SetProp('w:jc', ['w:val', 'center']),
      MergeProp('w:spacing', ['w:line', '480', 'w:lineRule', 'auto'])]);
    Expect('in the middle', Document.ParaLook(Document.Body, 1).Align = waCenter);
    Check('two lines', '480', IntToStr(Document.ParaLook(Document.Body, 1).Look.Line));
    CheckSaved('format', Document);
  finally
    Document.Free;
  end;
end;

procedure TestLists;
var
  Document: TWordDocument;

  function Markers: string;
  var
    Index: Integer;
  begin
    Result := '';
    for Index := 0 to Document.Body.Count - 1 do
      Result := Result + '[' + Document.Marker(Document.Body, Index).Text + ']';
  end;

begin
  Document := TWordDocument.CreateNew;
  try
    Document.InsertText('a'#10'b'#10'c');
    Document.SelectAll;
    Document.SetList(wlNumber);
    Check('numbers', '[1.][2.][3.]', Markers);
    Expect('they are numbers', Document.ListKind = wlNumber);
    PutCaret(Document, 1, 0);
    Document.ChangeLevel(1);
    Expect('a level below', (Document.Marker(Document.Body, 1).Text <> '2.') and
      (Document.Marker(Document.Body, 2).Text = '2.'));
    Document.ChangeLevel(-1);
    Check('and back', '[1.][2.][3.]', Markers);
    PutCaret(Document, 2, 1);
    Document.SplitParagraph;
    Check('the next number', '[1.][2.][3.][4.]', Markers);
    Document.SplitParagraph;
    Check('an empty one ends the list', '[1.][2.][3.][]', Markers);
    Document.InsertText('text');
    PutCaret(Document, 1, 0);
    Document.DeleteBack;
    Check('first the number goes', 'a/b/c/text', BodyText(Document));
    Check('without a number', '[1.][][2.][]', Markers);
    Document.SelectAll;
    Document.SetList(wlBullet);
    Expect('bullets', Document.ListKind = wlBullet);
    CheckSaved('lists', Document);
    Document.SetList(wlNone);
    Check('none', '[][][][]', Markers);
  finally
    Document.Free;
  end;
end;

procedure TestObjects;
const
  Png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5E' +
    'rkJggg==';
var
  Document: TWordDocument;
  Data: TBytes;
  Drawing: TWordDrawing;
  At: TWordPlace;
begin
  Document := TWordDocument.CreateNew;
  try
    Document.InsertText('go here now');
    SelectRange(Document, 0, 3, 0, 7);
    Document.InsertLink('https://example.com/?a=1&b=2', '');
    Check('the address', 'https://example.com/?a=1&b=2', Document.LinkAt(WordPlace(0, 5)));
    Check('not before', '', Document.LinkAt(WordPlace(0, 1)));
    CheckSaved('link', Document);
    PutCaret(Document, 0, 5);
    Document.RemoveLink;
    Check('no link', '', Document.LinkAt(WordPlace(0, 5)));
    Check('the text stays', 'go here now', BodyText(Document));

    PutCaret(Document, 0, 11);
    DecodeBase64(Png, Data);
    Document.InsertPicture(Data, 'png', 100, 50);
    Check('a picture', 'go here now*', BodyText(Document));
    Expect('it is there', Document.DrawingAt(WordPlace(0, 11)) <> nil);
    Document.ResizeDrawing(WordPlace(0, 11), 60, 30);
    Drawing := TWordDrawing.Create(Document.DrawingAt(WordPlace(0, 11)));
    Check('its size', '60x30', FloatToStr(Drawing.Width) + 'x' + FloatToStr(Drawing.Height));
    Check('one shape', '1', IntToStr(Drawing.Count));
    Expect('its bytes', SameBytes(Data, Document.Package.Read(Document.Package.Target(
      Document.Package.MainName, Drawing[0].Picture))));
    Drawing.Free;
    PutCaret(Document, 0, 0);
    Document.InsertField('PAGE');
    Check('a number of the page', '*go here now*', BodyText(Document));
    Document.Enter(Document.OpenHeader(0, True, whDefault));
    Document.InsertText('머리글');
    Expect('in the header', Document.Story.Kind = wtHeader);
    Check('its text', '머리글', Document.Story.Text(0));
    Expect('the section names it', Document.Sections[0].Headers[whDefault] <> '');
    Document.Enter(Document.Body);
    CheckSaved('objects', Document);
    Expect('no bookmark', not Document.BookmarkPlace('none', At));
  finally
    Document.Free;
  end;
end;

procedure TestSearch;
var
  Document: TWordDocument;
  First, Behind: TWordPlace;
begin
  Document := TWordDocument.CreateNew;
  try
    Document.InsertText('Apple pie'#10'an apple'#10'사과 apple');
    Check('counted', '3', IntToStr(Document.CountText('apple', False)));
    Check('with the case', '2', IntToStr(Document.CountText('apple', True)));
    Expect('found', Document.FindText('apple', WordPlace(1, 0), True, First, Behind));
    Check('where', '1:3', IntToStr(First.Para) + ':' + IntToStr(First.Offset));
    Expect('goes on at the start', Document.FindText('Pie', WordPlace(2, 0), False, First,
      Behind));
    Check('before', '0', IntToStr(First.Para));
    Check('replaced', '3', IntToStr(Document.ReplaceAll('apple', '감', False)));
    Check('the text', '감 pie/an 감/사과 감', BodyText(Document));
    Document.Undo;
    Check('at once', 'Apple pie/an apple/사과 apple', BodyText(Document));
  finally
    Document.Free;
  end;
end;

procedure TestTracking;
var
  Document: TWordDocument;
begin
  Document := TWordDocument.CreateNew;
  try
    Document.InsertText('old text');
    Document.Track := True;
    Document.InsertText(' new');
    SelectRange(Document, 0, 0, 0, 3);
    Document.DeleteSelection;
    Check('both are there', 'old text new', BodyText(Document));
    Expect('marked', Document.HasChanges and Holds('<w:ins ', BodyXml(Document)) and
      Holds('<w:delText', BodyXml(Document)));
    PutCaret(Document, 0, 8);
    Document.SplitParagraph;
    CheckSaved('tracking', Document);
    Document.ResolveAll(True);
    Check('accepted', ' text/ new', BodyText(Document));
    Expect('nothing left', not Document.HasChanges);
    Document.Undo;
    Document.ResolveAll(False);
    Check('rejected', 'old text', BodyText(Document));
  finally
    Document.Free;
  end;
end;

{ Many changes one after the other, all of them taken back }
procedure TestMany(const Name: string);
var
  Document: TWordDocument;
  Before, After, Copied: string;
  Step, Kind: Integer;

  function AnyPlace: TWordPlace;
  begin
    Result.Para := Random(Document.Story.Count);
    Result.Offset := Random(Length(Document.Story.Text(Result.Para)) + 1);
    Result := Document.Place(Result.Para, Result.Offset);
  end;

begin
  RandSeed := 7;
  Document := TWordDocument.Create(ReadBytes(Root + '/' + Name));
  Kind := 0;
  Step := 0;
  try
    Before := BodyXml(Document);
    Copied := '';
    try
      for Step := 1 to 150 do
      begin
        if Random(3) > 0 then
          Document.Select(AnyPlace, AnyPlace)
        else
          Document.Select(Document.Caret, Document.Caret);
        Kind := Random(17);
        case Kind of
          0: Document.InsertText('새 글');
          1: Document.InsertText('x'#10'y');
          2: Document.SplitParagraph;
          3: Document.DeleteBack;
          4: Document.DeleteForward(True);
          5: Document.ToggleText(wrBold);
          6: Document.FormatParas([SetProp('w:jc', ['w:val', 'center'])]);
          7: Document.SetList(TWordListKind(Random(3)));
          8: Document.SetStyle(Document.EnsureStyle('Heading2'));
          9: Document.InsertLink('https://example.com', 'link');
          10: Copied := Document.CopyBlocks;
          11: if Copied <> '' then Document.PasteBlocks(Copied);
          12: Document.Track := not Document.Track;
          13: Document.ResolveSelected(Random(2) = 0);
          14: Document.InsertBreak('page');
          15: Document.InsertField('PAGE');
          16: Document.ChangeLevel(1);
        end;
        Document.Marker(Document.Story, Document.Story.Count - 1);
        if Random(12) = 0 then
        begin
          After := BodyXml(Document);
          Document.Undo;
          Document.Redo;
          if After <> BodyXml(Document) then
            Check(Name + ' again ' + IntToStr(Kind), After, BodyXml(Document));
        end;
      end;
    except
      on E: Exception do
      begin
        Check(Name + ' step ' + IntToStr(Step) + ' kind ' + IntToStr(Kind), '',
          E.ClassName + ': ' + E.Message);
        DumpExceptionBackTrace(Output);
        Exit;
      end;
    end;
    CheckSaved('many-' + ExtractFileName(ExtractFileDir(Name)) + '-' +
      ChangeFileExt(ExtractFileName(Name), ''), Document);
    while Document.CanUndo do
      Document.Undo;
    Check(Name + ' taken back', Before, BodyXml(Document));
  finally
    Document.Free;
  end;
end;

{ Tables: the cells of a row as "text", with *n for more columns and ^ for one that belongs to
  the cell above }
function Picture(Table: TWordTable; Document: TWordDocument): string;
var
  Row: TWordRow;
  Cell: TWordCell;
  I: Integer;
begin
  Result := '';
  for Row in Table.Rows do
  begin
    Result := Result + '[';
    for Cell in Row.Cells do
    begin
      if Cell <> Row.Cells[0] then
        Result := Result + '|';
      if Cell.RowSpan = 0 then
        Result := Result + '^'
      else
        for I := Cell.FirstPara to Cell.LastPara do
        begin
          if I > Cell.FirstPara then
            Result := Result + '+';
          Result := Result + Document.Story.Text(I);
        end;
      if Cell.Span > 1 then
        Result := Result + '*' + IntToStr(Cell.Span);
    end;
    Result := Result + ']';
  end;
end;

function FirstTable(Document: TWordDocument): TWordTable;
var
  Block: TWordBlock;
begin
  for Block in Document.Story.Blocks do
    if Block.Table <> nil then
      Exit(Block.Table);
  Result := nil;
end;

procedure SelectCells(Document: TWordDocument; Row, Col, LastRow, LastCol: Integer);
var
  Table: TWordTable;
begin
  Table := FirstTable(Document);
  PutCaret(Document, Table.CellAt(Row, Col).FirstPara, 0);
  Document.Select(Document.Caret, WordPlace(Table.CellAt(LastRow, LastCol).FirstPara, 0));
end;

procedure TestTables;
var
  Document: TWordDocument;
  Letter: Char;
  Before: string;
  Cell: TWordCell;

  procedure Shows(const What, Wanted: string);
  begin
    Check('table: ' + What, Wanted, Picture(FirstTable(Document), Document));
  end;

begin
  Document := TWordDocument.CreateNew;
  try
    InsertWordTable(Document, 3, 3);
    Expect('the caret is in it', Document.Story.CellOf(Document.Caret.Para) <> nil);
    Check('and a paragraph behind', '10', IntToStr(Document.Body.Count));
    for Letter := 'a' to 'i' do
    begin
      Document.InsertText(Letter);
      if Letter < 'i' then
        Expect('next', SelectNextCell(Document, True));
    end;
    Expect('no next one', not SelectNextCell(Document, True));
    Shows('filled', '[a|b|c][d|e|f][g|h|i]');
    Before := BodyXml(Document);
    SelectCells(Document, 1, 1, 1, 1);
    InsertTableRow(Document, True);
    Shows('a row below', '[a|b|c][d|e|f][||][g|h|i]');
    CheckPlace('in the new row', Document, 7, 0);
    Document.Undo;
    InsertTableRow(Document, False);
    Shows('a row above', '[a|b|c][||][d|e|f][g|h|i]');
    Document.Undo;
    InsertTableColumn(Document, True);
    Shows('a column behind', '[a|b||c][d|e||f][g|h||i]');
    Document.Undo;
    InsertTableColumn(Document, False);
    Shows('a column before', '[a||b|c][d||e|f][g||h|i]');
    Document.Undo;
    Check('taken back', Before, BodyXml(Document));
    DeleteTableRows(Document);
    Shows('a row less', '[a|b|c][g|h|i]');
    Document.Undo;
    SelectCells(Document, 1, 1, 1, 1);
    DeleteTableColumns(Document);
    Shows('a column less', '[a|c][d|f][g|i]');
    Document.Undo;

    SelectCells(Document, 0, 0, 1, 1);
    Expect('four cells', SelectedCells(Document).IsWide);
    MergeTableCells(Document);
    Shows('merged', '[a+b+d+e*2|c][^*2|f][g|h|i]');
    CheckSaved('merged', Document);
    PutCaret(Document, 0, 0);
    InsertTableRow(Document, True);
    Shows('a row below merged cells', '[a+b+d+e*2|c][^*2|f][*2|][g|h|i]');
    Document.Undo;
    SelectCells(Document, 0, 2, 0, 2);
    InsertTableRow(Document, True);
    Shows('a row through merged cells', '[a+b+d+e*2|c][^*2|][^*2|f][g|h|i]');
    DeleteTableRows(Document);
    DeleteTableRows(Document);
    Shows('the first rows are gone', '[a+b+d+e*2|c][g|h|i]');
    Document.Undo;
    Document.Undo;
    Document.Undo;
    SelectCells(Document, 2, 0, 2, 0);
    DeleteTableColumns(Document);
    Shows('a column of merged cells', '[a+b+d+e|c][^|f][h|i]');
    Document.Undo;
    PutCaret(Document, 0, 0);
    SplitTableCells(Document, 2, 2);
    Shows('split again', '[a+b+d+e||c][||f][g|h|i]');
    Document.Undo;
    SelectCells(Document, 2, 2, 2, 2);
    SplitTableCells(Document, 2, 3);
    Shows('split', '[a+b+d+e*2|c*3][^*2|f*3][g|h|i||][^|^|||]');
    CheckSaved('split', Document);
    SetCellBorders(Document, wbOutside, 'double', 12, 'FF0000');
    FormatCells(Document, [SetProp('w:shd', ['w:val', 'clear', 'w:color', 'auto', 'w:fill',
      'FFFF00'])]);
    Expect('its color', Holds('w:fill="FFFF00"', BodyXml(Document)));
    FormatRows(Document, [SwitchProp('w:tblHeader', True)]);
    FormatTable(Document, [SetProp('w:jc', ['w:val', 'center'])]);
    { A new row looks like the one it is made from, in the file as well. }
    Document.FormatParas([SetProp('w:jc', ['w:val', 'center'])]);
    InsertTableRow(Document, True);
    CheckSaved('a row like the others', Document);
    DeleteTableRows(Document);
    MoveColumnEdge(Document, FirstTable(Document), 0, 300);
    SetRowHeight(Document, FirstTable(Document), 0, 900);
    EvenColumns(Document);
    CheckSaved('table', Document);
    while Document.CanUndo and (BodyXml(Document) <> Before) do
      Document.Undo;
    Check('back again', Before, BodyXml(Document));

    PutCaret(Document, 4, 1);
    InsertWordTable(Document, 2, 2);
    Cell := Document.Story.CellOf(Document.Caret.Para);
    Expect('a table in a cell', (Cell <> nil) and (Cell.Table.Outer <> nil));
    InsertTableRow(Document, True);
    Check('more rows', '3', IntToStr(Length(
      Document.Story.CellOf(Document.Caret.Para).Table.Rows)));
    CheckSaved('nested', Document);
    DeleteWordTable(Document);
    Check('without it', 'a/b/c/d/e//f/g/h/i/', BodyText(Document));
    DeleteWordTable(Document);
    Check('without any', '', BodyText(Document));
  finally
    Document.Free;
  end;
end;

{ Every row of a table must fill the same columns, and every cell must end with a paragraph. }
function TableProblem(Document: TWordDocument): string;

  function InBlocks(const Blocks: TWordBlocks): string; forward;

  function InTable(Table: TWordTable): string;
  var
    Row: TWordRow;
    Cell: TWordCell;
    Col: Integer;
  begin
    for Row in Table.Rows do
    begin
      if Row.Cells = nil then Exit('a row without cells');
      Col := Row.Before;
      for Cell in Row.Cells do
      begin
        Inc(Col, Cell.Span);
        if Cell.Blocks = nil then Exit('an empty cell');
        if Cell.Blocks[High(Cell.Blocks)].Table <> nil then Exit('a table at the end');
        Result := InBlocks(Cell.Blocks);
        if Result <> '' then Exit;
      end;
      Inc(Col, WholeOf(ValOf(Row.Properties, 'w:gridAfter'), 0));
      if Col <> Table.ColCount then
        Exit(IntToStr(Col) + ' of ' + IntToStr(Table.ColCount) + ' columns');
    end;
    Result := '';
  end;

  function InBlocks(const Blocks: TWordBlocks): string;
  var
    Block: TWordBlock;
  begin
    for Block in Blocks do
      if Block.Table <> nil then
      begin
        Result := InTable(Block.Table);
        if Result <> '' then Exit;
      end;
    Result := '';
  end;

begin
  Result := InBlocks(Document.Story.Blocks);
end;

procedure TestManyTables;
var
  Document: TWordDocument;
  Round, Step, Kind: Integer;
  Before, Problem: string;

  function EnsureInside(Para: Integer): Integer;
  begin
    Result := Para;
    if Result < 0 then
      Result := 0;
    if Result >= Document.Story.Count then
      Result := Document.Story.Count - 1;
  end;

  procedure AnyCells;
  var
    A, B: Integer;
  begin
    if Document.Story.CellOf(Document.Caret.Para) = nil then
      PutCaret(Document, Random(Document.Story.Count), 0);
    A := EnsureInside(Document.Caret.Para + Random(9) - 4);
    B := EnsureInside(A + Random(12) - 3);
    SelectRange(Document, A, 0, B, 0);
  end;

begin
  RandSeed := 11;
  for Round := 1 to 40 do
  begin
    Document := TWordDocument.CreateNew;
    try
      InsertWordTable(Document, 4, 4);
      Before := BodyXml(Document);
      Problem := '';
      Kind := 0;
      Step := 0;
      try
        for Step := 1 to 60 do
        begin
          AnyCells;
          Kind := Random(13);
          case Kind of
            0: InsertTableRow(Document, Random(2) = 0);
            1: InsertTableColumn(Document, Random(2) = 0);
            2: DeleteTableRows(Document);
            3: DeleteTableColumns(Document);
            4, 5: MergeTableCells(Document);
            6, 7: SplitTableCells(Document, 1 + Random(3), 1 + Random(3));
            8: SetCellBorders(Document, TWordBorderSet(Random(8)), 'single', 8, 'auto');
            9: InsertWordTable(Document, 2, 2);
            10: Document.InsertText('t');
            11: Document.SetList(wlNumber);
            12: FormatCells(Document, [SetProp('w:vAlign', ['w:val', 'center'])]);
          end;
          Problem := TableProblem(Document);
          if Problem <> '' then Break;
        end;
      except
        on E: Exception do
        begin
          Problem := E.Message;
          DumpExceptionBackTrace(Output);
        end;
      end;
      Check('tables ' + IntToStr(Round) + ' step ' + IntToStr(Step) + ' kind ' +
        IntToStr(Kind), '', Problem);
      CheckSaved('tables-' + IntToStr(Round), Document);
      while Document.CanUndo and (BodyXml(Document) <> Before) do
        Document.Undo;
      Check('tables taken back', Before, BodyXml(Document));
    finally
      Document.Free;
    end;
  end;
end;

procedure TestRefused;
var
  Reason: string;
begin
  Reason := '';
  try
    TWordDocument.Create(ReadBytes(Root +
      '/apps/docs/tests/encrypted-fixtures/office-agile-password.docx')).Free;
  except
    on E: EWordFile do
      Reason := E.Message;
  end;
  Check('a file with a password', 'encrypted', Reason);
  Reason := '';
  try
    TWordDocument.Create(BytesOfText('hello')).Free;
  except
    on E: Exception do
      Reason := 'refused';
  end;
  Check('no file of Word', 'refused', Reason);
end;

begin
  Root := ExtractFileDir(ExpandFileName(ParamStr(1))) + '/files';
  OutFolder := ParamStr(2);
  RunGolden(ParamStr(1));
  TestTyping;
  TestFormat;
  TestLists;
  TestObjects;
  TestSearch;
  TestTracking;
  TestTables;
  TestManyTables;
  TestMany('apps/docs/tests/pagination-corpus/docx/kitchen-sink.docx');
  TestMany('apps/docs/tests/pagination-corpus/docx/06-with-footnotes.docx');
  TestMany('apps/docs/tests/pagination-corpus/docx/11-multi-tables.docx');
  TestMany('packages/docx2hwp/tests/fixtures/notice.docx');
  TestMany('packages/docx2hwp/tests/fixtures/deep.docx');
  TestMany('packages/docx2hwp/tests/fixtures/markdown-tables.docx');
  TestRefused;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
