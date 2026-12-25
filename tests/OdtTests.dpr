{ The tests of the engine for OpenDocument texts. The golden cases hold what the original engine
  opens: see golden-odt.ts. The second parameter is the golden file of the Word tests, whose
  documents are saved as OpenDocument texts here. Run with run.sh. With a folder as the third
  parameter, the files that the tests make are written there. }
program OdtTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Math, Office.Json, Office.ZipArchive, Office.Drawio.Xml, Office.Word.Types,
  Office.Word.Styles, Office.Word.Content, Office.Word.Document, Office.Word.Tables,
  Office.Odt.Files, Office.Odt.Reader, Office.Odt.Writer;

const
  Now0 = 46000;

var
  Checks, Failures: Integer;
  Root, OutFolder: string;

procedure Check(const What, Wanted, Got: string);
begin
  Inc(Checks);
  if Wanted = Got then Exit;
  Inc(Failures);
  if Failures > 40 then Exit;
  WriteLn('FAILED ', What);
  WriteLn('  wanted ', QuoteJson(Copy(Wanted, 1, 400)));
  WriteLn('  got    ', QuoteJson(Copy(Got, 1, 400)));
end;

procedure Expect(const What: string; Value: Boolean);
begin
  Check(What, 'True', BoolToStr(Value, True));
end;

{ Shows the first line that differs. }
procedure CheckLines(const What, Wanted, Got: string);
var
  A, B: TStringList;
  I: Integer;
begin
  if Wanted = Got then
  begin
    Inc(Checks);
    Exit;
  end;
  A := TStringList.Create;
  B := TStringList.Create;
  try
    A.Text := Wanted;
    B.Text := Got;
    I := 0;
    while (I < A.Count) and (I < B.Count) and (A[I] = B[I]) do
      Inc(I);
    A.Add('(end)');
    B.Add('(end)');
    Check(What + ', line ' + IntToStr(I), A[I], B[I]);
  finally
    A.Free;
    B.Free;
  end;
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

function SameBytes(const A, B: TBytes): Boolean;
begin
  Result := (Length(A) = Length(B)) and ((A = nil) or CompareMem(@A[0], @B[0], Length(A)));
end;

{ The text of a part of the file }
function PartText(const Bytes: TBytes; const Name: string): string;
var
  Archive: TZipArchive;
  Data: TBytes;
begin
  Result := '';
  Archive := TZipArchive.Create(Bytes);
  try
    if Archive.Read(Name, Data) then
      Result := TextOfBytes(Data);
  finally
    Archive.Free;
  end;
end;

function WithPart(const Bytes: TBytes; const Name, Text: string): TBytes;
var
  Archive: TZipArchive;
begin
  Archive := TZipArchive.Create(Bytes);
  try
    Result := Archive.Rewrite([NamedBytes(Name, Text)], Now0);
  finally
    Archive.Free;
  end;
end;

function Holds(const Part, Text: string): Boolean;
begin
  Result := Pos(Part, Text) > 0;
end;

{ What a story shows, one line for every paragraph and for every change of the letters }
procedure DescribeStory(Document: TWordDocument; Story: TWordStory; Lines: TStrings);
var
  I: Integer;
  Look: TWordParaResult;
  Letters: TWordRunResult;
  Content: TWordContent;
  Piece: TWordPiece;
  Cell: TWordCell;
  Tab: TWordTab;
  Row, Last, Text, Part: string;

  procedure Flush;
  begin
    if Text <> '' then
      Lines.Add('  ' + Last + ' "' + Text + '"');
    Text := '';
  end;

begin
  for I := 0 to Story.Count - 1 do
  begin
    Cell := Story.CellOf(I);
    { What is in a cell under a merged one cannot be seen. }
    if (Cell <> nil) and (Cell.RowSpan = 0) then Continue;
    Content := Story.Content(I);
    Look := Document.ParaLook(Story, I);
    with Look.Look do
    begin
      Row := Format('P %d|%d|%d|%d|%d|%d|%d:%d|%d%d%d%d|%s|', [Ord(Look.Align), Left, Right,
        First, Look.SpaceBefore, Look.SpaceAfter, IfThen(Line = 0, 240, Line), Ord(LineRule),
        Ord(wpKeepNext in IsOn), Ord(wpKeepLines in IsOn), Ord(wpPageBreak in IsOn),
        Ord(wpBidi in IsOn), Shading]);
      for Tab in Tabs do
        Row := Row + IntToStr(Tab.Pos) + ',';
    end;
    Row := Row + ' H' + IntToStr(Document.Styles.HeadingOf(Content.PPr)) + ' [' +
      Document.Marker(Story, I).Text + ']';
    if Cell <> nil then
      Row := Row + Format(' R%d C%d %dx%d', [Cell.Row, Cell.Col, Cell.RowSpan, Cell.Span]);
    Lines.Add(Row);
    Last := '';
    Text := '';
    for Piece in Content.Pieces do
    begin
      if Piece.Run = nil then Continue;
      Letters := Document.Styles.ResolveRun(Piece.Run.Child('w:rPr'), Look,
        Document.TablePlace(Cell));
      with Letters.Look do
        Row := Format('%d|%d%d%d%d%d|%d|%d|%d|%s|%s|%s|%s', [Size, Ord(wrBold in IsOn),
          Ord(wrItalic in IsOn), Ord(HasUnderline), Ord(wrStrike in IsOn), Ord(wrVanish in IsOn),
          Ord(Caps), Spacing, Ord(Vertical), StringReplace(UpperCase(Color), 'AUTO', '', []),
          Shading, Ascii, EastAsia]);
      Part := Copy(Content.Text, Piece.Start + 1, Piece.Count);
      if (Row <> Last) or (Part = ObjectSign) then
        Flush;
      Last := Row;
      if Part = ObjectSign then
        Lines.Add('  *')
      else
        Text := Text + StringReplace(Part, #10, '\n', [rfReplaceAll]);
    end;
    Flush;
  end;
end;

function DescribeBody(Document: TWordDocument): string;
var
  Lines: TStringList;
begin
  Lines := TStringList.Create;
  try
    DescribeStory(Document, Document.Body, Lines);
    Result := Lines.Text;
  finally
    Lines.Free;
  end;
end;

{ With the pages and their headers }
function Describe(Document: TWordDocument): string;
var
  Lines: TStringList;
  Section: TWordSection;
  Kind: TWordHeaderKind;

  procedure Head(PartKind: TWordStoryKind; const Id: string);
  begin
    if Id = '' then Exit;
    Lines.Add('-- ' + IntToStr(Ord(Kind)));
    DescribeStory(Document, Document.PartStory(PartKind, Id), Lines);
  end;

begin
  Lines := TStringList.Create;
  try
    DescribeStory(Document, Document.Body, Lines);
    for Section in Document.Sections do
    begin
      Lines.Add(Format('S %d %d | %d %d %d %d | %d %d | %d %d | %d', [Section.Width,
        Section.Height, Section.Top, Section.Bottom, Section.Left, Section.Right,
        Length(Section.Columns), Ord(Section.TitlePage), Section.PageStart, Section.Grid,
        Ord(Section.Landscape)]));
      for Kind := Low(Kind) to High(Kind) do
        if ((Kind <> whFirst) or Section.TitlePage) and ((Kind <> whEven) or
          Document.EvenOdd) then
        begin
          Head(wtHeader, Section.Headers[Kind]);
          Head(wtFooter, Section.Footers[Kind]);
        end;
    end;
    Result := Lines.Text;
  finally
    Lines.Free;
  end;
end;

{ The letters of the body, without what separates them }
function Letters(Document: TWordDocument): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to Document.Body.Count - 1 do
    Result := Result + StringReplace(StringReplace(Document.Body.Text(I), ObjectSign, '',
      [rfReplaceAll]), #12, '', [rfReplaceAll]);
end;

{ Editing at random }

function EditOnce(Document: TWordDocument): string;
const
  Names: array[0..14] of string = ('type', 'type', 'split', 'back', 'forward', 'delete', 'bold',
    'size', 'center', 'indent', 'heading', 'number', 'bullet', 'plain', 'table');
var
  Para, Offset, Last, Behind, I, Kind: Integer;
  Range: TWordCellRange;

  function IsCovered(Index: Integer): Boolean;
  begin
    Result := (Document.Body.CellOf(Index) <> nil) and (Document.Body.CellOf(Index).RowSpan = 0);
  end;

  { A place between two letters }
  function Somewhere(Index: Integer): Integer;
  var
    Text: string;
  begin
    Text := Document.ParaText(Index);
    Result := Random(Length(Text) + 1);
    while (Result > 0) and (Result < Length(Text)) and (Ord(Text[Result + 1]) and $C0 = $80) do
      Dec(Result);
  end;

begin
  Document.Enter(Document.Body);
  repeat
    Para := Random(Document.Body.Count);
  until not IsCovered(Para);
  Offset := Somewhere(Para);
  Last := Min(Document.Body.Count - 1, Para + Random(3));
  for I := Para to Last do
    if IsCovered(I) then
      Last := Para;
  Behind := Somewhere(Last);
  Kind := Random(Length(Names));
  Document.Select(Document.Place(Para, Offset), Document.Place(Para, Offset));
  if Kind in [5, 6, 7, 11] then
    Document.Select(Document.Place(Para, Offset), Document.Place(Last, Behind));
  case Kind of
    0, 1: Document.InsertText('새 글 xy');
    2:
      begin
        Document.SplitParagraph;
        Document.InsertText('abc');
      end;
    3: Document.DeleteBack;
    4: Document.DeleteForward;
    5: Document.DeleteSelection;
    6: Document.ToggleText(wrBold);
    7: Document.FormatText([SetProp('w:sz', ['w:val', '36'])]);
    8: Document.FormatParas([SetProp('w:jc', ['w:val', 'center'])]);
    9: Document.FormatParas([MergeProp('w:ind', ['w:left', '800'])]);
    10: Document.SetStyle(Document.EnsureStyle('Heading2'));
    11: Document.SetList(wlNumber);
    12: Document.SetList(wlBullet);
    13: Document.SetList(wlNone);
  else
    Range := SelectedCells(Document);
    if not Range.IsGiven or not CanChangeCells(Range.Table) then
      InsertWordTable(Document, 2, 3)
    else
      case Random(6) of
        0: InsertTableRow(Document, True);
        1: InsertTableColumn(Document, True);
        2: DeleteTableRows(Document);
        3: DeleteTableColumns(Document);
        4: SplitTableCells(Document, 2, 2);
      else
        DeleteWordTable(Document);
      end;
  end;
  Result := Format(' %s %d:%d-%d', [Names[Kind], Para, Offset, Last]);
end;

{ What is saved after some changes must show the same when it is opened again. }
procedure TestEdits(const Name: string; const Bytes: TBytes; Seed, Steps: Integer);
var
  Bridge, Again: TOdtBridge;
  Document, Other: TWordDocument;
  Losses: TStringList;
  Log: string;
  I: Integer;
  Data: TBytes;
begin
  RandSeed := Seed;
  Log := '';
  Bridge := nil;
  Again := nil;
  Document := nil;
  Other := nil;
  Losses := TStringList.Create;
  try
    try
      Bridge := ReadOdt(Bytes, Now0);
      Document := TWordDocument.Create(Bridge.Bytes);
      for I := 1 to Steps do
        Log := Log + EditOnce(Document);
      Data := WriteOdt(Document, Bridge, Now0, Losses);
      WriteBytes(Name + '-' + IntToStr(Seed) + '.odt', Data);
      Again := ReadOdt(Data, Now0);
      Other := TWordDocument.Create(Again.Bytes);
      CheckLines(Name + ' edited:' + Log, DescribeBody(Document), DescribeBody(Other));
    except
      on E: Exception do
        Check(Name + ' edited:' + Log, '', E.ClassName + ': ' + E.Message);
    end;
  finally
    Losses.Free;
    Other.Free;
    Document.Free;
    Again.Free;
    Bridge.Free;
  end;
end;

{ Files of the original engine }

{ Two things are better here than in the original, which puts a picture in the place of a table of
  contents, and only the number that was saved in the place of a page number. }
function AsOriginal(const Text: string): string;
const
  Letters = '  20|00000|0|0|0|000000||함초롬바탕|함초롬바탕 "';
begin
  Result := StringReplace(Text, 'P 4|0|0|0|0|0|384:0|0000||8500,8787, H0 []'#10 + Letters +
    'toc entry"'#10, 'P 1|0|0|0|0|0|240:0|0000|| H0 []'#10'  *'#10, []);
  Result := StringReplace(Result, Letters + '쪽 "'#10'  *'#10 + Letters + ' 번호"', Letters +
    '쪽 3 번호"', []);
end;

procedure TestGolden(const Name: string; const Odt, Docx: TBytes);
var
  Bridge: TOdtBridge;
  Mine, Original: TWordDocument;
  Losses: TStringList;
  Seed: Integer;
begin
  Original := nil;
  Mine := nil;
  Losses := TStringList.Create;
  Bridge := ReadOdt(Odt, Now0);
  try
    Mine := TWordDocument.Create(Bridge.Bytes);
    Original := TWordDocument.Create(Docx);
    CheckLines(Name + ' reads like the original', DescribeBody(Original),
      AsOriginal(DescribeBody(Mine)));
    Expect(Name + ' is saved as it was', SameBytes(Odt, WriteOdt(Mine, Bridge, Now0, Losses)));
    Check(Name + ' loses nothing', '', Losses.CommaText);
  finally
    Bridge.Free;
    Original.Free;
    Mine.Free;
    Losses.Free;
  end;
  for Seed := 1 to 30 do
    TestEdits(Name, Odt, Seed, 1 + Seed mod 6);
end;

{ Documents of Word }

procedure TestExport(const Name: string; const Docx: TBytes; Index: Integer);
var
  Document, Other: TWordDocument;
  Bridge: TOdtBridge;
  Losses: TStringList;
  Data: TBytes;
begin
  Document := TWordDocument.Create(Docx);
  Losses := TStringList.Create;
  Bridge := nil;
  Other := nil;
  try
    try
      Data := WriteOdt(Document, nil, Now0, Losses);
      WriteBytes(IntToStr(Index) + '.odt', Data);
      Bridge := ReadOdt(Data, Now0);
      Other := TWordDocument.Create(Bridge.Bytes);
      if Losses.IndexOf('equations') < 0 then
        Check(Name + ' as an OpenDocument text', Letters(Document), Letters(Other));
      Expect(Name + ' is saved as it was', SameBytes(Data, WriteOdt(Other, Bridge, Now0, Losses)));
    except
      on E: Exception do
        Check(Name, '', E.ClassName + ': ' + E.Message);
    end;
  finally
    Losses.Free;
    Document.Free;
    Other.Free;
    Bridge.Free;
  end;
  TestEdits(Name, Data, 100 + Index, 1 + Index mod 6);
end;

{ Things that golden cases do not say }

procedure TestNew;
var
  Document, Other: TWordDocument;
  Bridge: TOdtBridge;
  Losses: TStringList;
  Data: TBytes;
  Text, Styles: string;
  Table: TWordTable;
begin
  Document := TWordDocument.CreateNew;
  Losses := TStringList.Create;
  Bridge := nil;
  Other := nil;
  try
    Document.SetStyle(Document.EnsureStyle('Heading1'));
    Document.InsertText('제목');
    Document.SplitParagraph;
    Document.SetStyle('');
    Document.InsertText('one  two'#9'three');
    Document.SplitParagraph;
    Document.SetList(wlNumber);
    Document.InsertText('first');
    Document.SplitParagraph;
    Document.InsertText('second');
    Document.SplitParagraph;
    Document.SetList(wlNone);
    Document.FormatParas([SetProp('w:bidi', []), MergeProp('w:ind', ['w:left', '400'])]);
    Document.InsertText('right to left');
    Document.SplitParagraph;
    Document.FormatParas([DropProp('w:bidi'), DropProp('w:ind'),
      SetProp('w:contextualSpacing', [])]);
    Document.FormatText([SetProp('w:vanish', [])]);
    Document.InsertText('hidden');
    Document.SplitParagraph;
    InsertWordTable(Document, 2, 2);
    Document.InsertText('cell');
    Data := WriteOdt(Document, nil, Now0, Losses);
    WriteBytes('new.odt', Data);
    Check('nothing is lost', '', Losses.CommaText);
    Text := PartText(Data, 'content.xml');
    Styles := PartText(Data, 'styles.xml');
    Expect('a heading', Holds('<text:h ', Text) and Holds('text:outline-level="1"', Text));
    Expect('a list', Holds('<text:list ', Text));
    Expect('two spaces and a tab', Holds('one <text:s/>two<text:tab/>three', Text));
    Expect('from right to left', Holds('style:writing-mode="rl-tb"', Text));
    Expect('hidden letters', Holds('text:display="none"', Text));
    Expect('no space between', Holds('style:contextual-spacing="true"', Text));
    Expect('a table', Holds('<table:table ', Text));
    Expect('a page', Holds('<style:master-page ', Styles));
    Bridge := ReadOdt(Data, Now0);
    Other := TWordDocument.Create(Bridge.Bytes);
    CheckLines('a new document', Describe(Document), Describe(Other));
    { A table that was half as wide as the page }
    Table := Document.Body.CellOf(Document.Caret.Para).Table;
    FormatTable(Document, [SetProp('w:tblW', ['w:w', '2500', 'w:type', 'pct'])]);
    Expect('there is a table', Table <> nil);
    Text := PartText(WriteOdt(Document, nil, Now0, Losses), 'content.xml');
    Expect('half of it', Holds('style:width="7.', Text) or Holds('style:width="8.', Text));
  finally
    Losses.Free;
    Document.Free;
    Other.Free;
    Bridge.Free;
  end;
end;

{ A table whose columns are together wider than itself. textutil of macOS writes such files, with
  the same share for every column. }
procedure TestWideColumns;

  procedure TryWith(const What, Shares, Wanted: string);
  var
    Document: TWordDocument;
    Bridge: TOdtBridge;
    Losses: TStringList;
    Data: TBytes;
    Text, Got: string;
    At, Till, Width: Integer;
  begin
    Document := TWordDocument.CreateNew;
    Losses := TStringList.Create;
    Bridge := nil;
    try
      InsertWordTable(Document, 2, 3);
      Document.InsertText('cell');
      Data := WriteOdt(Document, nil, Now0, Losses);
      Text := PartText(Data, 'content.xml');
      At := Pos('style:width="', Text) + Length('style:width="');
      Till := Pos('"', Text, At);
      Text := Copy(Text, 1, At - 1) + '7.0in' + Copy(Text, Till, MaxInt);
      At := 1;
      repeat
        At := Pos('style:column-width="', Text, At);
        if At = 0 then Break;
        Inc(At, Length('style:column-width="'));
        Till := Pos('"', Text, At);
        Text := Copy(Text, 1, At - 1) + '3.4625in' + '"' + Shares + Copy(Text, Till + 1, MaxInt);
      until False;
      Data := WithPart(Data, 'content.xml', Text);
      Document.Free;
      Document := nil;
      Bridge := ReadOdt(Data, Now0);
      Document := TWordDocument.Create(Bridge.Bytes);
      Got := '';
      for Width in Document.Body.CellOf(Document.Caret.Para).Table.Grid do
        Got := Got + IntToStr(Width) + ' ';
      Check(What, Wanted, Trim(Got));
      Expect(What + ', saved as it was',
        SameBytes(Data, WriteOdt(Document, Bridge, Now0, Losses)));
    finally
      Losses.Free;
      Document.Free;
      Bridge.Free;
    end;
  end;

begin
  TryWith('columns too wide', '', '3360 3360 3360');
  TryWith('columns too wide with shares', ' style:rel-column-width="32767*"', '3360 3360 3360');
end;

procedure TestRefused;

  procedure Refuse(const What: string; const Bytes: TBytes);
  var
    Reason: string;
  begin
    Reason := '';
    try
      ReadOdt(Bytes, Now0).Free;
    except
      on E: Exception do
        Reason := 'refused';
    end;
    Check(What, 'refused', Reason);
  end;

begin
  Refuse('no archive', BytesOfText('hello'));
  Refuse('a file of Word', ReadBytes(Root + '/packages/docx2hwp/tests/fixtures/notice.docx'));
end;

procedure RunGolden(const Name: string);
var
  Lines: TStringList;
  Line: string;
  Item: TJson;
  Odt, Docx: TBytes;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(Name);
    for Line in Lines do
    begin
      Item := TJson.Parse(Line);
      try
        DecodeBase64(TextOf(Item.Find('odt')), Odt);
        DecodeBase64(TextOf(Item.Find('docx')), Docx);
        TestGolden(TextOf(Item.Find('name')), Odt, Docx);
      finally
        Item.Free;
      end;
    end;
  finally
    Lines.Free;
  end;
end;

procedure RunWordFiles(const Name: string);
var
  Lines: TStringList;
  Item: TJson;
  Index: Integer;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(Name);
    for Index := 0 to Lines.Count - 1 do
      if Pos('{"op":"file"', Lines[Index]) = 1 then
      begin
        Item := TJson.Parse(Lines[Index]);
        try
          TestExport(TextOf(Item.Find('in')), ReadBytes(Root + '/' + TextOf(Item.Find('in'))),
            Index);
        finally
          Item.Free;
        end;
      end;
  finally
    Lines.Free;
  end;
end;

begin
  Root := ExtractFileDir(ExpandFileName(ParamStr(1))) + '/files';
  OutFolder := ParamStr(3);
  RunGolden(ParamStr(1));
  TestNew;
  TestWideColumns;
  TestRefused;
  RunWordFiles(ParamStr(2));
  WriteLn('OdtTests: ', Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
