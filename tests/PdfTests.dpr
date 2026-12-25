{ Compares what this program reads and paints of PDF files with what PDFium does. The results of
  that are in golden-pdf.jsonl. After that come changes, saving, passwords and what is made from
  a file. They are looked at in the saved bytes, opened anew.

    PdfTests golden-pdf.jsonl folder-of-the-repository }
program PdfTests;

{$mode delphi}{$H+}

uses
  {$ifdef unix}cwstring,{$endif}
  Classes, SysUtils, Math, base64, Office.Json, Office.ZipArchive, Office.Pdf.Objects,
  Office.Pdf.Raster, Office.Pdf.Paint, Office.Pdf.Text, Office.Pdf.Document, Office.Pdf.Notes,
  Office.Pdf.Edit, Office.Pdf.Convert, Office.Epub.Book, Office.Word.Document;

const
  Grid = 16;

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

procedure CheckText(const Expected, Found, What: string);
begin
  Check(Expected = Found, Format('%s: expected "%s", got "%s"', [What, Expected, Found]));
end;

function ReadBytes(const Name: string): TBytes;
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

function TextOfPage(Doc: TPdfDocument; Page: Integer): string;
var
  Text: TPdfPageText;
begin
  Text := TPdfPageText.Create(Doc.Store, Doc[Page]);
  try
    Result := Text.TextOf(0, High(Text.Letters));
  finally
    Text.Free;
  end;
end;

{ Without spaces, and with the letters in order: PDFium reads lines in another one at times. }
function LettersOf(const Text: string): string;
var
  Wide: UnicodeString;
  Counts: array of Integer;
  I, K: Integer;
begin
  Wide := UTF8Decode(Text);
  SetLength(Counts, 65536);
  for I := 1 to Length(Wide) do
    if (Wide[I] > ' ') and (Ord(Wide[I]) <> $A0) then
      Inc(Counts[Ord(Wide[I])]);
  Result := '';
  for I := 0 to High(Counts) do
    if Counts[I] > 0 then
    begin
      K := Counts[I];
      Result := Result + UTF8Encode(UnicodeString(WideChar(I))) + IntToStr(K) + ' ';
    end;
end;

procedure CheckPage(Doc: TPdfDocument; Index: Integer; Line: TJson; const Which: string);
var
  Surface: TPdfSurface;
  M: TPdfMatrix;
  W, H, Zoom, Worst, Total, Gray: Double;
  Wide, High_, X, Y, I: Integer;
  Sums, Counts: array[0..Grid * Grid - 1] of Double;
  Color: TRgba;
begin
  Doc.PageSize(Index, W, H);
  Check((Abs(W - Member(Line, 'size')[0].AsNumber) < 0.02) and
    (Abs(H - Member(Line, 'size')[1].AsNumber) < 0.02), Format('%s: %g x %g', [Which, W, H]));
  CheckText(LettersOf(TextOf(Member(Line, 'letters'))), LettersOf(TextOfPage(Doc, Index)),
    Which + ' letters');
  Zoom := 256 / Max(W, H);
  Wide := Round(W * Zoom);
  High_ := Round(H * Zoom);
  Surface := TPdfSurface.Create(Wide, High_);
  try
    Surface.Clear($FFFFFFFF);
    M := PageMatrix(Doc[Index], Zoom, W, H);
    PaintPage(Doc.Store, Doc[Index], Surface, M, False);
    FillChar(Sums, SizeOf(Sums), 0);
    FillChar(Counts, SizeOf(Counts), 0);
    for Y := 0 to High_ - 1 do
      for X := 0 to Wide - 1 do
      begin
        Color := Surface.Pixels[Y * Wide + X];
        I := Y * Grid div High_ * Grid + X * Grid div Wide;
        Sums[I] := Sums[I] + ((Color and $FF) * 30 + (Color shr 8 and $FF) * 59 +
          (Color shr 16 and $FF) * 11) / 100;
        Counts[I] := Counts[I] + 1;
      end;
  finally
    Surface.Free;
  end;
  Worst := 0;
  Total := 0;
  for I := 0 to High(Sums) do
  begin
    Gray := Abs(Sums[I] / Counts[I] - Member(Line, 'grays')[I].AsNumber);
    Worst := Max(Worst, Gray);
    Total := Total + Gray;
  end;
  { Fonts that are not in the file are others there, and on each computer. }
  Check((Worst < 40) and (Total / Length(Sums) < 3.5 + 6 * Ord(Pos('text ', Which) = 1)), Format('%s looks alike: %.1f, %.1f',
    [Which, Worst, Total / Length(Sums)]));
end;

procedure CheckFile(Line: TJson);
var
  Data: TBytes;
  Doc: TPdfDocument;
  Name, Password: string;
  I: Integer;
begin
  Name := TextOf(Member(Line, 'file'));
  Password := TextOf(Member(Line, 'password'));
  if Member(Line, 'data') <> nil then
    Data := BytesOf(DecodeStringBase64(TextOf(Member(Line, 'data'))))
  else
    Data := ReadBytes(Root + Name);
  if Password <> '' then
    try
      TPdfDocument.Create(Data, 'something else').Free;
      Check(False, Name + ' needs the password');
    except
      on E: EPdfPassword do Check(True, '');
    end;
  Doc := TPdfDocument.Create(Data, Password);
  try
    Check(Doc.PageCount >= Member(Line, 'pages').Count, Name + ' pages');
    for I := 0 to Member(Line, 'pages').Count - 1 do
      CheckPage(Doc, I, Member(Line, 'pages')[I], Format('%s %d', [ExtractFileName(Name), I + 1]));
  finally
    Doc.Free;
  end;
end;

procedure CheckGolden(const FileName: string);
var
  Lines: TStringList;
  Line: TJson;
  I: Integer;
begin
  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(FileName);
    for I := 0 to Lines.Count - 1 do
      if Lines[I] <> '' then
      begin
        Line := TJson.Parse(Lines[I]);
        try
          CheckFile(Line);
        finally
          Line.Free;
        end;
      end;
  finally
    Lines.Free;
  end;
end;

function Holds(const Data: TBytes; const Text: string): Boolean;
begin
  Result := Pos(Text, StringOf(Data)) > 0;
end;

function StringOfBytes(const Data: TBytes): RawByteString;
begin
  SetLength(Result, Length(Data));
  if Data <> nil then
    Move(Data[0], Result[1], Length(Data));
end;

{ Saves it and opens what came out }
function Again(var Doc: TPdfDocument; const Password: string = ''): TBytes;
begin
  Result := Doc.Save;
  Doc.Free;
  Doc := nil;
  Doc := TPdfDocument.Create(Result, Password);
end;

function Plain(Size: Double = 12): TPdfTextLook;
begin
  Result := TextLook('Helvetica', Size, RgbaBytes(0, 0, 0, 255));
end;

procedure CheckChanges;
var
  Doc, Other: TPdfDocument;
  Old, Data: TBytes;
  W, H: Double;
  Root_: TPdfOutlineItem;
  Info: TPdfInfo;
  Rects: TPdfRects;
  List: TIntegers;
begin
  Old := ReadBytes(Root + 'apps/pdf/tests/fixtures/plain-sample.pdf');
  Doc := TPdfDocument.Create(Old);
  try
    Data := Doc.Save;
    Check((Length(Data) = Length(Old)) and CompareMem(@Data[0], @Old[0], Length(Old)),
      'unchanged, all bytes stay');
    Doc.BeginStep('글자');
    InsertText(Doc, 0, 72, 700, 300, '더한 글 added', Plain);
    Doc.EndStep;
    Check(Doc.Modified and Doc.CanUndo, 'changed');
    Doc.Undo;
    Check(not Doc.Modified and (Pos('added', TextOfPage(Doc, 0)) = 0), 'undone');
    Doc.Redo;
    Data := Again(Doc);
    Check((Length(Data) > Length(Old)) and CompareMem(@Data[0], @Old[0], Length(Old)),
      'what is new comes behind the old bytes');
    Check(Pos('더한 글 added', TextOfPage(Doc, 0)) > 0, 'the text is in the file');

    { Pages }
    Doc.BeginStep('쪽');
    Doc.InsertBlank(1, 300, 500);
    Doc.RotatePages([1], 90);
    Doc.EndStep;
    Again(Doc);
    Doc.PageSize(1, W, H);
    Check((Abs(W - 500) < 0.1) and (Abs(H - 300) < 0.1), 'a page on its side');
    Other := TPdfDocument.Create(Doc.Extract([0]));
    try
      Check((Other.PageCount = 1) and (Pos('added', TextOfPage(Other, 0)) > 0), 'taken out');
      Doc.BeginStep('쪽');
      Doc.InsertFrom(Other, nil, Doc.PageCount);
      Doc.EndStep;
    finally
      Other.Free;
    end;
    Again(Doc);
    Check(Pos('added', TextOfPage(Doc, Doc.PageCount - 1)) > 0, 'and put in');
    Doc.BeginStep('쪽');
    Doc.DeletePages([0]);
    Doc.EndStep;
    Again(Doc);
    Doc.PageSize(0, W, H);
    Check(Abs(W - 500) < 0.1, 'the first page is gone');

    { What stands for the whole file }
    Root_ := Doc.ReadOutline;
    try
      Root_.Add('첫째', 0).Add('안쪽', 1);
      Doc.BeginStep('책갈피');
      Doc.WriteOutline(Root_);
      Info := Doc.Info;
      Info.Title := '한글 제목 (1)';
      Doc.SetInfo(Info);
      Doc.EndStep;
    finally
      Root_.Free;
    end;
    Again(Doc);
    Root_ := Doc.ReadOutline;
    try
      CheckText('안쪽', Root_[Root_.Count - 1][0].Title, 'bookmarks');
      Check(Root_[Root_.Count - 1][0].Place.Page = 1, 'which lead to pages');
    finally
      Root_.Free;
    end;
    CheckText('한글 제목 (1)', Doc.Info.Title, 'the title');

    { Text that is taken out cannot be found in any part of the file. }
    Doc.BeginStep('글자');
    Doc.RotatePages([0], 270);
    InsertText(Doc, 0, 72, 200, 200, 'secret-4711', Plain);
    Doc.EndStep;
    Again(Doc);
    Check(Pos('secret-4711', TextOfPage(Doc, 0)) > 0, 'a secret');
    SetLength(Rects, 1);
    Rects[0] := PdfRect(60, 150, 290, 215);
    Doc.BeginStep('마스킹');
    RedactPage(Doc, 0, Rects);
    Doc.EndStep;
    Data := Again(Doc);
    CheckText('', Trim(TextOfPage(Doc, 0)), 'is gone');
    Check(Pos(RawByteString('%%EOF'), Copy(StringOfBytes(Data), 1, Length(Data) - 20)) = 0,
      'and no older state is left in the file');

    { Marks that repeat }
    List := AllPages(Doc.PageCount);
    Doc.BeginStep('워터마크');
    SetWatermark(Doc, List, '대외비', 35, 0.2, 0.11, RgbaBytes(200, 0, 0, 255));
    Doc.EndStep;
    Again(Doc);
    Check(Pos('대외비', TextOfPage(Doc, 1)) > 0, 'a watermark');
    Doc.BeginStep('워터마크');
    RemoveStamps(Doc, List);
    Doc.EndStep;
    Again(Doc);
    Check(Pos('대외비', TextOfPage(Doc, 1)) = 0, 'that can be taken away after saving');
  finally
    Doc.Free;
  end;
end;

procedure CheckPasswords;
var
  Doc: TPdfDocument;
  Data: TBytes;
  Refused: Boolean;
begin
  Doc := TPdfDocument.CreateNew;
  try
    Doc.BeginStep('시험');
    InsertText(Doc, 0, 72, 700, 300, 'locked 글', Plain);
    Doc.SetPasswords('열쇠 key', 'owner', -3904 or 4 or 2048);
    Doc.EndStep;
    Data := Doc.Save;
    Refused := False;
    try
      TPdfDocument.Create(Data).Free;
    except
      on E: EPdfPassword do Refused := True;
    end;
    Check(Refused, 'it asks for the password');
    Doc.Free;
    Doc := nil;
    Doc := TPdfDocument.Create(Data, '열쇠 key');
    Check(Pos('locked 글', TextOfPage(Doc, 0)) > 0, 'and opens with it');
    Check(not Doc.MayChange, 'but only to be read');
    Doc.Free;
    Doc := nil;
    Doc := TPdfDocument.Create(Data, 'owner');
    Check(Doc.MayChange, 'the owner may change it');
    Doc.BeginStep('시험');
    AddNote(Doc, 0, 100, 500, '메모 안', RgbaBytes(255, 200, 0, 255));
    Doc.EndStep;
    Again(Doc, 'owner');
    CheckText('메모 안', ReadNotes(Doc, 0)[0].Text, 'and it stays locked');
    Check(Doc.IsEncrypted, 'as it was');
    Doc.BeginStep('시험');
    Doc.SetPasswords('', '');
    Doc.EndStep;
    Again(Doc);
    Check(not Doc.IsEncrypted and (Pos('locked 글', TextOfPage(Doc, 0)) > 0), 'open for all');
  finally
    Doc.Free;
  end;
end;

procedure CheckNotes;
var
  Doc: TPdfDocument;
  Text: TPdfPageText;
  Notes: TPdfNotes;
  Fields: TPdfFields;
begin
  Doc := TPdfDocument.CreateNew;
  try
    Doc.BeginStep('시험');
    InsertText(Doc, 0, 72, 700, 400, 'one two three', Plain(20));
    Doc.EndStep;
    Text := TPdfPageText.Create(Doc.Store, Doc[0]);
    try
      Doc.BeginStep('주석');
      AddMark(Doc, 0, pmHighlight, Text.Quads(4, 6), RgbaBytes(255, 222, 89, 255));
      AddShape(Doc, 0, psEllipse, PdfRect(100, 300, 200, 400), RgbaBytes(200, 0, 0, 255), 3);
      AddTextBox(Doc, 0, PdfRect(100, 200, 300, 260), '상자 글', Plain);
      AddLink(Doc, 0, PdfRect(100, 100, 200, 120), 'https://example.com/', -1);
      Doc.EndStep;
    finally
      Text.Free;
    end;
    Again(Doc);
    Notes := ReadNotes(Doc, 0);
    Check(Length(Notes) = 3, 'three notes and a link');
    CheckText('Highlight', Notes[0].Kind, 'the mark');
    Doc.BeginStep('주석');
    SetNoteRect(Doc, 0, Notes[1].Num, PdfRect(300, 300, 400, 350));
    Doc.EndStep;
    Again(Doc);
    Check(Abs(ReadNotes(Doc, 0)[1].Rect.X1 - 300) < 3, 'moved');
    Doc.BeginStep('주석');
    FlattenPages(Doc, [0]);
    Doc.EndStep;
    Again(Doc);
    Check((ReadNotes(Doc, 0) = nil) and (Length(ReadNotes(Doc, 0, True)) = 1),
      'they are part of the page now, and the link stays');
    Check(Pos('상자 글', TextOfPage(Doc, 0)) > 0, 'with their text');

    { Fields }
    Doc.BeginStep('양식');
    AddField(Doc, 0, fkText, PdfRect(72, 600, 300, 620), 'name', []);
    AddField(Doc, 0, fkCheck, PdfRect(72, 560, 86, 574), 'yes', []);
    AddField(Doc, 0, fkCombo, PdfRect(72, 520, 300, 540), 'city', ['서울', '부산']);
    Doc.EndStep;
    Again(Doc);
    Fields := ReadFields(Doc);
    Check(Length(Fields) = 3, 'three fields');
    Doc.BeginStep('양식');
    SetField(Doc, Fields[0], '홍길동');
    SetField(Doc, Fields[1], Fields[1].Widgets[0].OnState);
    SetField(Doc, Fields[2], '부산');
    Doc.EndStep;
    Again(Doc);
    Fields := ReadFields(Doc);
    CheckText('홍길동', Fields[0].Value, 'a text');
    Check(Fields[1].Value <> 'Off', 'a tick');
    CheckText('부산', Fields[2].Value, 'and one of a list');
  finally
    Doc.Free;
  end;
end;

{ Paragraphs are found one by one, and letters keep their look when others are written. }
procedure CheckParagraphs;
var
  Doc: TPdfDocument;
  Text: TPdfPageText;
  Block: TPdfTextBlock;
  Found: TArray<TPdfFound>;
  Bold: TPdfTextLook;
  Lines: Integer;
  Right: Double;

  procedure Read;
  begin
    FreeAndNil(Text);
    Text := TPdfPageText.Create(Doc.Store, Doc[0]);
  end;

  procedure Look(X, Y: Double);
  begin
    Block := BlockAt(Text, X, Y);
  end;

  function IsBoldAt(const Part: string): Boolean;
  var
    F: TArray<TPdfFound>;
  begin
    F := Text.Find(Part, True, False);
    Result := (F <> nil) and Text.Letters[F[0].First].Font.Style.IsBold and
      Text.Letters[F[0].Last].Font.Style.IsBold;
  end;

  function RightEnd: Double;
  var
    K: Integer;
  begin
    Result := 0;
    for K := 0 to High(Text.Lines) do
      Result := Max(Result, Text.Lines[K].X2);
  end;

begin
  Bold := Plain(11);
  Bold.IsBold := True;
  Text := nil;
  Doc := TPdfDocument.CreateNew;
  try
    Doc.BeginStep('시험');
    InsertText(Doc, 0, 72, 780, 450, '1. Heading in bold', Bold);
    InsertText(Doc, 0, 72, 765, 460, 'The first paragraph has some lines that reach the right ' +
      'end', Plain(11));
    InsertText(Doc, 0, 72, 750, 460, 'and a second one, which is shorter.', Plain(11));
    InsertText(Doc, 0, 72, 735, 460, 'A second paragraph begins here without any more space ab',
      Plain(11));
    InsertText(Doc, 0, 72, 720, 460, 'ove it, and it ends', Plain(11));
    InsertText(Doc, 0, 160, 720, 460, 'strong words', Bold);
    InsertText(Doc, 0, 72, 705, 460, '- an item of a list', Plain(11));
    Doc.EndStep;
    Again(Doc);
    Read;
    Look(100, 774);
    CheckText('1. Heading in bold', Block.Text, 'the heading alone');
    Look(100, 759);
    Check((Block.LastLine - Block.FirstLine = 1) and (Pos('The first', Block.Text) = 1),
      'the first paragraph: ' + Block.Text);
    Look(100, 729);
    Check((Block.LastLine - Block.FirstLine = 1) and (Pos('A second', Block.Text) = 1),
      'the second paragraph: ' + Block.Text);
    Check(IsBoldAt('strong') and not IsBoldAt('ends'), 'mixed');
    Lines := Length(Text.Lines);
    ReplaceBlock(Doc, 0, Text, Block, StringReplace(Block.Text, 'ends', 'ends [new]', []),
      Block.Look);
    Again(Doc);
    Read;
    Check(Pos('ends [new]', TextOfPage(Doc, 0)) > 0, 'written');
    Check(IsBoldAt('strong words') and not IsBoldAt('[new]') and not IsBoldAt('it ends') and
      not IsBoldAt('A second'), 'every letter keeps its look');
    Check(Length(Text.Lines) = Lines, 'and no line is added');

    { Longer words stay within the paragraph. }
    Found := Text.Find('paragraph', True, False);
    Check(Length(Found) = 2, 'two places');
    ReplaceFound(Doc, 0, Text, Found, 'much longer paragraph');
    Again(Doc);
    Read;
    Check(Length(Text.Find('much longer paragraph', True, False)) = 2, 'both replaced');
    Check(RightEnd < 372, Format('nothing goes beyond the end: %g', [RightEnd]));
    Check(IsBoldAt('strong words') and IsBoldAt('Heading') and not IsBoldAt('The first'),
      'and the look stays');
    Check(Length(Text.Lines) = Lines, 'in the same lines');

    { A sentence that ends in the next line is no list. }
    Doc.BeginStep('시험');
    Doc.InsertBlank(0, 500, 400);
    InsertText(Doc, 0, 40, 380, 400, '이 문단은 다음 줄에서 끝나는 문장으로 되어 있고 여기까지 이어진', Plain(11));
    InsertText(Doc, 0, 40, 365, 400, '다. 그리고 한 문장이 더 있어서 셋째 줄까지 그대로 이어져 끝이 난', Plain(11));
    InsertText(Doc, 0, 40, 350, 400, '다.', Plain(11));
    InsertText(Doc, 0, 40, 335, 400, '다음 문단.      ', Plain(11));
    Doc.EndStep;
    Again(Doc);
    Read;
    Look(60, 374);
    Check(Block.LastLine - Block.FirstLine = 2, 'one paragraph: ' + Block.Text);
    ReplaceBlock(Doc, 0, Text, Block, StringReplace(Block.Text, '문장으로', '문장[수정]으로', []),
      Block.Look);
    Again(Doc);
    Read;
    Check(Length(Text.Lines) = 4, Format('room is made in it: %d lines', [Length(Text.Lines)]));
    { Space at the end of a line, even over the margin, makes no room. }
    Doc.BeginStep('시험');
    Doc.InsertBlank(0, 500, 400);
    InsertText(Doc, 0, 40, 380, 0, '3. One line that goes right up to the margin' +
      StringOfChar(' ', 12), Plain(11));
    Doc.EndStep;
    Again(Doc);
    Read;
    Right := Text.Letters[Text.Find('margin', True, False)[0].Last].Quad.Right;
    ReplaceFound(Doc, 0, Text, Text.Find('line', True, False), 'very long line');
    Again(Doc);
    Read;
    Check(Text.Letters[Text.Find('margin', True, False)[0].Last].Quad.Right < Right + 0.5,
      'the end stays');
  finally
    Text.Free;
    Doc.Free;
  end;
end;

procedure CheckConversions;
var
  Doc: TPdfDocument;
  Contents: TPdfContents;
  Files: TNamedBytesArray;
  Markdown: string;
  Word: TWordDocument;
  Book: TEpubBook;
  I: Integer;
  Data: TBytes;
begin
  Doc := TPdfDocument.CreateNew;
  Contents := nil;
  Word := nil;
  Book := nil;
  try
    Doc.BeginStep('시험');
    InsertText(Doc, 0, 72, 780, 400, '큰 제목', Plain(26));
    for I := 0 to 9 do
      InsertText(Doc, 0, 72, 720 - I * 15, 450, Format('이 줄은 본문의 %d번째 줄이고 모두 한 문단으로 이어진다', [I + 1]), Plain(11));
    InsertText(Doc, 0, 72, 540, 400, '- 첫 항목', Plain(11));
    InsertText(Doc, 0, 72, 520, 400, '- 둘째 항목', Plain(11));
    InsertText(Doc, 0, 72, 480, 400, '————————', Plain(26));
    Doc.EndStep;
    Contents := TPdfContents.Create(Doc, AllPages(1));
    Markdown := PdfToMarkdown(Contents, 'images', Files);
    Check(Pos('# 큰 제목', Markdown) = 1, 'a heading: ' + Markdown);
    Check(Pos('- 둘째 항목', Markdown) > 0, 'a list');
    Check(Pos('# —', Markdown) = 0, 'dashes are no heading');
    Check(Files = nil, 'no pictures');
    Word := TWordDocument.Create(PdfToWord(Contents, Doc));
    CheckText('큰 제목', Word.ParaText(0), 'in Word');
    Book := TEpubBook.Create(PdfToEpub(Contents, Doc, '책'));
    Check(Pos('둘째 항목', Book.Text) > 0, 'as a book');
    CheckText('책', Book.Title, 'with a title');
    Data := PageToPicture(Doc, 0, 72, False);
    Check(Holds(Data, 'IHDR'), 'as a picture');
    Data := PageToPicture(Doc, 0, 72, True);
    Check((Data[0] = $FF) and (Data[1] = $D8), 'and a JPEG');
    Check(Holds(Reduced(Doc), '%PDF-'), 'smaller');
  finally
    Book.Free;
    Word.Free;
    Contents.Free;
    Doc.Free;
  end;
end;

{ Files that are cut off or have errors are opened as far as that goes, and never stop the
  program. }
procedure CheckBroken;
var
  Whole, Data: TBytes;
  Doc: TPdfDocument;
  I, K, Opened: Integer;
begin
  Whole := ReadBytes(Root + 'packages/pdf2docx/tests/fixtures/invoice-text-merge.pdf');
  RandSeed := 4711;
  Opened := 0;
  for I := 1 to 60 do
  begin
    Data := Copy(Whole);
    if Odd(I) then
      SetLength(Data, Length(Data) * I div 61)
    else
      for K := 1 to 20 do
        Data[Random(Length(Data))] := Random(256);
    try
      Doc := TPdfDocument.Create(Data);
      try
        for K := 0 to Min(2, Doc.PageCount) - 1 do
          TextOfPage(Doc, K);
        Inc(Opened);
      finally
        Doc.Free;
      end;
    except
      on E: EPdfFile do ;
    end;
  end;
  Check(Opened > 30, Format('broken files: %d of 60 could be read', [Opened]));
end;

begin
  Root := IncludeTrailingPathDelimiter(ParamStr(2));
  CheckGolden(ParamStr(1));
  CheckChanges;
  CheckPasswords;
  CheckNotes;
  CheckParagraphs;
  CheckConversions;
  CheckBroken;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
