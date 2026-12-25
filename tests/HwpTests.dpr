{ Compares what this program reads from HWP documents with what the engine of the office finds in
  them, and what it makes of Word documents with the result of packages/docx2hwp. Both are in
  golden-hwp.jsonl. All of them are also written in both forms and read again.

    HwpTests golden-hwp.jsonl <root of the repository> }
program HwpTests;

{$mode delphi}{$H+}

uses
  {$ifdef unix}cwstring,{$endif}
  Classes, SysUtils, StrUtils, Office.Json, Office.Word.Document, Office.Hwp.Types, Office.Hwp.Document,
  Office.Hwp.Binary, Office.Hwp.Xml, Office.Hwp.Layout, Office.HwpView, Office.Hwp.FromWord;

const
  { Another number of pages than the engine of the office finds, with the number that this program
    finds: why is in docs/tracking/decisions/0262. }
  OtherPages: array[0..3] of string = ('caption-footnote-flow-ieum17.hwp=7',
    'spacing-after-omitted-ladder.hwp=3', 'probe-off.docx=2',
    'markdown-tables.docx=6');
  { Word documents of which this program keeps more: formulas as text, and tables in tables of
    any depth }
  MoreTexts: array[0..2] of string = ('fixture-kitchen-sink.docx', 'kitchen-sink.docx',
    'deep.docx');

var
  Checks, Failures: Integer;
  Root: string;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
end;

{ The letters of a paragraph as the golden file has them }
function LettersOf(Para: THwpPara): string;
var
  I: Integer;
  Letters: UnicodeString;
begin
  Letters := '';
  I := 0;
  while I < Length(Para.Text) do
  begin
    case Ord(Para.Text[I + 1]) of
      9, 10: Letters := Letters + Para.Text[I + 1];
      30, 31: Letters := Letters + ' ';
      0..8, 11..23, 25..29: ;
    else
      Letters := Letters + Copy(Para.Text, I + 1, Para.UnitsAt(I));
    end;
    Inc(I, Para.UnitsAt(I));
  end;
  Result := UTF8Encode(Letters);
end;

{ The paragraphs in the order in which they begin }
procedure ListTexts(List: THwpList; Texts: TStrings);
var
  I, J, K: Integer;
  Control: THwpControl;
  Caption: THwpList;
begin
  for I := 0 to List.Count - 1 do
  begin
    Texts.Add(LettersOf(List[I]));
    for J := 0 to High(List[I].Controls) do
    begin
      Control := List[I].Controls[J];
      { The pages behind the text are not in it. }
      if Control is THwpSectionDef then Continue;
      Caption := nil;
      if (Control is THwpObject) and (THwpObject(Control).Caption <> nil) then
        Caption := THwpObject(Control).Caption.List;
      if (Caption <> nil) and (Control is THwpTable) then
        ListTexts(Caption, Texts);
      for K := 0 to Control.ListCount - 1 do
        if (Control.ListAt(K) <> Caption) or not (Control is THwpTable) then
          ListTexts(Control.ListAt(K), Texts);
    end;
  end;
end;

procedure TextsOf(Document: THwpDocument; Texts: TStrings);
var
  I: Integer;
begin
  Texts.Clear;
  for I := 0 to High(Document.Sections) do
    ListTexts(Document.Sections[I].List, Texts);
end;

function PagesOf(Document: THwpDocument): Integer;
var
  Layout: THwpLayout;
begin
  Layout := THwpLayout.Create(Document);
  try
    Layout.Update;
    Result := Layout.PageCount;
  finally
    Layout.Free;
  end;
end;

function BytesOf(const Name: string): TBytes;
var
  Stream: TBytesStream;
begin
  Stream := TBytesStream.Create;
  try
    Stream.LoadFromFile(Name);
    Result := Copy(Stream.Bytes, 0, Stream.Size);
  finally
    Stream.Free;
  end;
end;

procedure CompareTexts(Expected, Actual: TStrings; const What: string);
var
  I: Integer;
begin
  I := 0;
  while (I < Expected.Count) and (I < Actual.Count) and (Expected[I] = Actual[I]) do
    Inc(I);
  if (I = Expected.Count) and (I = Actual.Count) then
    Check(True, What)
  else if I = Expected.Count then
    Check(False, What + ': more text: ' + Actual[I])
  else if I = Actual.Count then
    Check(False, What + ': less text: ' + Expected[I])
  else
    Check(False, Format('%s: paragraph %d: expected "%s", got "%s"', [What, I, Expected[I],
      Actual[I]]));
end;

{ The corners of a picture in a file of Hangul: from the upper left one to the right and around.
  Our own program would also show them when they are read and written in a wrong order. }
procedure TestCorners;
var
  Document, Again: THwpDocument;

  procedure CheckIn(List: THwpList; const What: string; var Count: Integer);
  var
    I, J, K: Integer;
    Control: THwpControl;
  begin
    for I := 0 to List.Count - 1 do
      for J := 0 to High(List[I].Controls) do
      begin
        Control := List[I].Controls[J];
        if (Control is THwpShape) and (THwpShape(Control).Drawing.Kind = hdPicture) then
        begin
          Inc(Count);
          with THwpShape(Control).Drawing do
            Check((Length(Points) = 4) and (Points[0].X = 0) and (Points[0].Y = 0) and
              (Points[1].X > 0) and (Points[1].Y = 0) and (Points[2].X = Points[1].X) and
              (Points[2].Y > 0) and (Points[3].X = 0) and (Points[3].Y = Points[2].Y), What);
        end;
        for K := 0 to Control.ListCount - 1 do
          CheckIn(Control.ListAt(K), What, Count);
      end;
  end;

var
  Count: Integer;
begin
  Count := 0;
  Document := ReadHwpBytes(BytesOf(Root +
    'apps/hwp/tests/fixtures/cell-picture-pushes-text-line.hwp'));
  CheckIn(Document.Sections[0].List, 'the corners of a picture', Count);
  Check(Count > 0, 'there is a picture');
  { Written anew, and not as they were }
  Again := ReadHwpBytes(WriteHwpx(Document));
  Document.Free;
  Document := ReadHwpBytes(WriteHwp(Again));
  CheckIn(Document.Sections[0].List, 'the corners of a picture that was written', Count);
  Document.Free;
  Again.Free;
end;

procedure TestCase(Golden: TJson);
var
  Name: string;
  Document, Again: THwpDocument;
  Word: TWordDocument;
  Expected, Actual: TStringList;
  I, Pages, Wanted: Integer;
  IsWord: Boolean;
begin
  Name := Member(Golden, 'file').AsString;
  IsWord := Member(Golden, 'kind').AsString = 'word';
  Document := nil;
  Expected := TStringList.Create;
  Actual := TStringList.Create;
  try
    if IsWord then
    begin
      Word := TWordDocument.Create(BytesOf(Root + Name));
      try
        Document := WordToHwp(Word, nil);
      finally
        Word.Free;
      end;
    end
    else
      Document := ReadHwpBytes(BytesOf(Root + Name));
    for I := 0 to Golden.Find('texts').Count - 1 do
      Expected.Add(Golden.Find('texts')[I].AsString);
    TextsOf(Document, Actual);
    if MatchStr(ExtractFileName(Name), MoreTexts) then
      Check(Actual.Count >= Expected.Count, Name + ' has less text')
    else
      CompareTexts(Expected, Actual, Name);
    Pages := PagesOf(Document);
    Wanted := Round(Golden.Find('pages').AsNumber);
    for I := 0 to High(OtherPages) do
      if Pos(ExtractFileName(Name) + '=', OtherPages[I]) = 1 then
        Wanted := StrToInt(Copy(OtherPages[I], Pos('=', OtherPages[I]) + 1, MaxInt));
    Check(Pages = Wanted, Format('%s: %d pages instead of %d', [Name, Pages, Wanted]));
    Expected.Assign(Actual);
    Again := ReadHwpBytes(WriteHwp(Document));
    try
      TextsOf(Again, Actual);
      CompareTexts(Expected, Actual, Name + ' as HWP');
      Check(PagesOf(Again) = Pages, Name + ' as HWP has as many pages');
    finally
      Again.Free;
    end;
    Again := ReadHwpBytes(WriteHwpx(Document));
    try
      TextsOf(Again, Actual);
      CompareTexts(Expected, Actual, Name + ' as HWPX');
      Check(PagesOf(Again) = Pages, Name + ' as HWPX has as many pages');
    finally
      Again.Free;
    end;
  finally
    Document.Free;
    Expected.Free;
    Actual.Free;
  end;
end;

var
  Lines: TStringList;
  Golden: TJson;
  I: Integer;

begin
  Root := IncludeTrailingPathDelimiter(ParamStr(2));
  TestCorners;
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(ParamStr(1));
    for I := 0 to Lines.Count - 1 do
    begin
      Golden := TJson.Parse(Lines[I]);
      try
        TestCase(Golden);
      except
        on E: Exception do
        begin
          Check(False, Member(Golden, 'file').AsString + ': ' + E.Message);
          DumpExceptionBackTrace(Output);
        end;
      end;
      Golden.Free;
    end;
  finally
    Lines.Free;
  end;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
