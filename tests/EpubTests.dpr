{ Compares what this program reads from chapters and books, and what its edits make of them, with
  what packages/epub-engine makes. The results of that are in golden-epub.jsonl. After that come
  the parts that only this program has.

    EpubTests golden-epub.jsonl }
program EpubTests;

{$mode delphi}{$H+}

uses
  {$ifdef unix}cwstring,{$endif}
  Classes, SysUtils, DateUtils, Office.Json, Office.ZipArchive, Office.Drawio.Xml,
  Office.Epub.Xml, Office.Epub.Chapter, Office.Epub.Book;

var
  Checks, Failures: Integer;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
end;

procedure Same(const Found, Wanted, What: string);
begin
  Check(Found = Wanted, What + #10'  found  ' + Found + #10'  wanted ' + Wanted);
end;

{ The golden file counts in UTF-16. }
function Bytes(const Text: string; Units: Integer): Integer;
begin
  Result := Length(UTF8Encode(Copy(UTF8Decode(Text), 1, Units)));
end;

function NumberOf(Value: TJson; const Key: string): Integer;
begin
  Result := Round(Member(Value, Key).AsNumber);
end;

procedure CheckChapter(Line: TJson);
var
  Chapter: TEpubChapter;
  Source, Op, Plain, Wanted, Found, Which: string;
  Wide: UnicodeString;
  I, Index, A, B: Integer;
  Item, Change: TJson;
  Marks: TEpubMarks;
  Ranges: TEpubRanges;
  Refused: Boolean;
begin
  Source := TextOf(Member(Line, 'chapter'));
  Which := Copy(Source, Pos('<body>', Source) + 7, 30);
  Same(ChapterText(Source), TextOf(Member(Line, 'text')), 'text of ' + Which);
  Chapter := TEpubChapter.Create(Source);
  try
    Check(Chapter.IsBroken = (Member(Line, 'broken') <> nil), 'broken ' + Which);
    if Chapter.IsBroken then Exit;
    Check(Length(Chapter.Blocks) = Member(Line, 'blocks').Count, 'blocks of ' + Which);
    for I := 0 to High(Chapter.Blocks) do
    begin
      Item := Member(Line, 'blocks')[I];
      Same(Chapter.Blocks[I].Kind, TextOf(Member(Item, 'kind')), 'kind');
      Same(Chapter.Notation(I), TextOf(Member(Item, 'note')), 'notation');
      Same(Chapter.Notation(I, Marks, True), TextOf(Member(Item, 'bare')), 'without ruby');
      Same(Chapter.PlainText(I), TextOf(Member(Item, 'plain')), 'letters');
    end;
    Wide := UTF8Decode(Source);
    for I := 0 to Member(Line, 'edits').Count - 1 do
    begin
      Item := Member(Line, 'edits')[I];
      Index := NumberOf(Item, 'block');
      Op := TextOf(Member(Item, 'op'));
      Plain := Chapter.PlainText(Index);
      Refused := False;
      Ranges := nil;
      try
        if Op = 'delete' then
          Ranges := Chapter.Delete(Index)
        else if Op = 'merge' then
        begin
          if TextOf(Member(Item, 'with')) = 'next' then
            Ranges := Chapter.MergeNext(Index)
          else
            Ranges := Chapter.MergePrevious(Index);
        end
        else if Op = 'insert_after' then
          Ranges := Chapter.InsertAfter(Index, TextOf(Member(Item, 'text')))
        else if Op = 'replace' then
          Ranges := Chapter.Replace(Index, TextOf(Member(Item, 'text')))
        else if Op = 'toggle_mark' then
          Ranges := Chapter.ToggleMark(Index, TextOf(Member(Item, 'mark')) = 'bold', Bytes(Plain,
            NumberOf(Item, 'start')), Bytes(Plain, NumberOf(Item, 'end')))
        else
        begin
          A := NumberOf(Item, 'offset');
          B := Bytes(Plain, A);
          if A > Length(UTF8Decode(Plain)) then
            Inc(B);
          if Op = 'split' then
            Ranges := Chapter.Split(Index, B)
          else
            Ranges := Chapter.LineBreak(Index, B);
        end;
        Found := ApplyRanges(Source, Ranges);
      except
        on E: EEpubEdit do
          Refused := True;
      end;
      Change := Member(Item, 'result');
      Check(Refused = (Change = nil), 'refused ' + Item.ToText);
      if Refused or (Change = nil) then Continue;
      A := Round(Change[0].AsNumber);
      B := Round(Change[1].AsNumber);
      Wanted := UTF8Encode(Copy(Wide, 1, A) + UTF8Decode(TextOf(Change[2])) +
        Copy(Wide, Length(Wide) - B + 1, B));
      Same(Found, Wanted, Item.ToText);
    end;
  finally
    Chapter.Free;
  end;
end;

procedure CheckBook(Line: TJson);
const
  Reasons: array[TEpubRefusal] of string = ('damaged', 'too-large', 'not-epub', 'drm');
var
  Data, Out_: TBytes;
  Book, Again: TEpubBook;
  Name, Source: string;
  I: Integer;
  Item: TJson;
  Zip: TZipArchive;
begin
  Name := TextOf(Member(Line, 'book'));
  DecodeBase64(TextOf(Member(Line, 'bytes')), Data);
  Book := nil;
  try
    Book := TEpubBook.Create(Data);
  except
    on E: EEpubRefused do
    begin
      Same(Reasons[E.Reason], TextOf(Member(Line, 'refused')), Name);
      Exit;
    end;
  end;
  try
    Check(Member(Line, 'refused') = nil, Name + ' is refused');
    if Member(Line, 'refused') <> nil then Exit;
    Same(Book.Title, TextOf(Member(Line, 'title')), 'title');
    Same(Copy(Book.Version, 1, 1), TextOf(Member(Line, 'version')), 'version');
    Check(Book.IsFixed = Member(Line, 'fixed').AsBoolean, 'fixed ' + Name);
    Check(Book.IsVertical = Member(Line, 'vertical').AsBoolean, 'vertical ' + Name);
    Check(Book.ChapterCount = Member(Line, 'spine').Count, 'spine ' + Name);
    for I := 0 to Book.ChapterCount - 1 do
    begin
      Item := Member(Line, 'spine')[I];
      Same(Book.Chapters[I].Path, TextOf(Item[0]), 'path');
      Check(Book.Chapters[I].IsLinear = Item[1].AsBoolean, 'linear');
      Check(Book.Chapters[I].IsFixed = Item[2].AsBoolean, 'fixed chapter');
    end;
    Check(Book.TocCount = Member(Line, 'toc').Count, 'contents ' + Name);
    for I := 0 to Book.TocCount - 1 do
    begin
      Item := Member(Line, 'toc')[I];
      Same(Book.Toc[I].Title, TextOf(Item[0]), 'title in the contents');
      Same(Book.Toc[I].Path, TextOf(Item[1]), 'path in the contents');
      Same(Book.Toc[I].Fragment, TextOf(Item[2]), 'place in the contents');
      if IsNumber(Item[3]) then
        Check(Book.Toc[I].Chapter = Item[3].AsNumber, 'chapter in the contents')
      else
        Check(Book.Toc[I].Chapter < 0, 'no chapter in the contents');
      Check(Book.Toc[I].Depth = Item[4].AsNumber, 'depth in the contents');
    end;
    { Nothing changed, nothing written }
    Out_ := Book.Save(Now);
    Check((Length(Out_) = Length(Data)) and CompareMem(@Out_[0], @Data[0], Length(Data)),
      'the same bytes');
    Source := Book.SourceOf(0);
    Insert('<p>new</p>', Source, Pos('</body>', Source));
    { Not through SetSource, since some of them are locked }
    if Book.WhyLocked(0) <> '' then Exit;
    Book.SetSource(0, Source);
    Out_ := Book.Save(EncodeDateTime(2026, 12, 25, 1, 2, 3, 0));
    Again := TEpubBook.Create(Out_);
    try
      Same(Again.SourceOf(0), Source, 'chapter after saving');
      Again.ReadFile(Again.PackagePath, Data);
      Same(TextOfBytes(Data), TextOf(Member(Line, 'opf')), 'package after saving');
    finally
      Again.Free;
    end;
    Zip := TZipArchive.Create(Out_);
    Same(Zip.Parts[0].Name, 'mimetype', 'first part');
    Check(Zip.Parts[0].Method = 0, 'the type is not packed');
    Check(Zip.Count = Member(Line, 'names').Count, 'parts');
    for I := 0 to Zip.Count - 1 do
      Same(Zip.Parts[I].Name, TextOf(Member(Line, 'names')[I]), 'part');
    Zip.Free;
  finally
    Book.Free;
  end;
end;

{ Typing, finding and undoing }
procedure CheckEditing;
var
  Book: TEpubBook;
  Before: string;
  Hits: TEpubHits;

  procedure Put(const Body: string);
  var
    New: TNewBook;
  begin
    Book.Free;
    New := Default(TNewBook);
    New.Title := '책 & 글';
    SetLength(New.Chapters, 2);
    New.Chapters[0].Body := Body;
    New.Chapters[1].Title := '둘째';
    New.Chapters[1].Body := '<h1 id="h">둘째 장</h1><p>나비와 나무</p>';
    SetLength(New.Headings, 3);
    New.Headings[0].Level := 1;
    New.Headings[0].Text := '첫째';
    New.Headings[1].Level := 3;
    New.Headings[1].Text := '아래';
    New.Headings[2].Level := 1;
    New.Headings[2].Text := '둘째';
    New.Headings[2].Id := 'h';
    New.Headings[2].Chapter := 1;
    Book := TEpubBook.Create(BuildEpub(New, Now));
  end;

  procedure Body(const Wanted, What: string);
  var
    S: string;
  begin
    S := Book.SourceOf(0);
    S := Copy(S, Pos('<body>', S) + 7, MaxInt);
    Same(Copy(S, 1, Pos('</body>', S) - 1), Wanted, What);
  end;

begin
  Book := nil;
  Put('<p>가<b>나</b>다</p>');
  Same(Book.Title, '책 & 글', 'title of a new book');
  Check((Book.TocCount = 3) and (Book.Toc[1].Depth = 2) and (Book.Toc[2].Chapter = 1) and
    (Book.Toc[2].Depth = 1), 'contents of a new book');
  Book.Change(0, Book.Tree(0).TypeText(0, 6, '<라>'));
  Body('<p>가<b>나&lt;라&gt;</b>다</p>', 'typed behind bold letters');
  Book.Change(0, Book.Tree(0).Erase(0, 3, 11));
  Body('<p>가다</p>', 'erased with the element');
  Check(Book.Modified and Book.CanUndo, 'modified');
  Book.Undo;
  Book.Undo;
  Body('<p>가<b>나</b>다</p>', 'undone');
  Check(not Book.Modified and Book.CanRedo, 'as before');
  Book.Redo;
  Body('<p>가<b>나&lt;라&gt;</b>다</p>', 'done again');
  Put('<p>a <a href="#x">link</a></p><p id="k"/>');
  Book.Change(0, Book.Tree(0).TypeText(0, 6, '!'));
  Body('<p>a <a href="#x">link</a>!</p><p id="k"/>', 'typed behind a link');
  Book.Change(0, Book.Tree(0).TypeText(1, 0, 'x'));
  Body('<p>a <a href="#x">link</a>!</p><p id="k">x</p>', 'typed into an empty element');
  Put('<p>나무 <b>나</b>무 Tree tree</p><p>a<br/>b</p>');
  Hits := Book.Find('나무', False, False);
  Check((Length(Hits) = 3) and (Hits[2].Chapter = 1), 'found within elements');
  Check(Length(Book.Find('tree', False, False)) = 2, 'large and small letters');
  Check(Length(Book.Find('tree', True, False)) = 1, 'only small letters');
  Check(Length(Book.Find('Tre', False, True)) = 0, 'whole words');
  Before := Book.SourceOf(1);
  Check(Book.ReplaceAll('나무', '숲 & 산', False, False) = 3, 'replaced');
  Body('<p>숲 &amp; 산 <b>숲 &amp; 산</b> Tree tree</p><p>a<br/>b</p>', 'all replaced');
  Book.Undo;
  Same(Book.SourceOf(1), Before, 'all chapters undone at once');
  Book.Change(0, Book.Tree(0).Erase(1, 1, 2));
  Body('<p>나무 <b>나</b>무 Tree tree</p><p>ab</p>', 'a break erased');
  Book.BeginStep('x');
  Book.Change(0, Book.Tree(0).Delete(0));
  Book.DropStep;
  Body('<p>나무 <b>나</b>무 Tree tree</p><p>ab</p>', 'dropped');
  Book.Free;
end;

var
  Lines: TStringList;
  Line: TJson;
  I: Integer;
begin
  Lines := TStringList.Create;
  Lines.LoadFromFile(ParamStr(1));
  for I := 0 to Lines.Count - 1 do
  begin
    if Lines[I] = '' then Continue;
    Line := TJson.Parse(Lines[I]);
    if Member(Line, 'chapter') <> nil then
      CheckChapter(Line)
    else
      CheckBook(Line);
    Line.Free;
  end;
  Lines.Free;
  CheckEditing;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
