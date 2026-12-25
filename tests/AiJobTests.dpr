{ Tests of the work that takes many requests: a book in another language and pages that are only
  pictures. The answers are made here, and no model is asked. Build with VCL_HEADLESS defined; see
  run.sh. }
program AiJobTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Vcl.Backend, Vcl.Backend.Headless, Vcl.Forms, TimerPump, Office.Json,
  Office.Ai.Types, Office.Ai.Jobs, Office.Ai.Epubs, Office.Ai.Translate, Office.Ai.Scans,
  Office.ZipArchive, Office.Epub.Xml, Office.Epub.Chapter, Office.Epub.Book, Office.Pdf.Document;

type
  TAnswer = function(Request: TAiRequest; Number: Integer): string;

  { Answers at once, as Answer says. '!' and a text is a failure. }
  TScripted = class(TAiTurn)
  protected
    procedure Halt_(IsDone: Boolean); override;
  public
    procedure Start(Request: TAiRequest); override;
  end;

  TMaker = class
    function Make(Owner: TComponent; Request: TAiRequest): TAiTurn;
  end;

var
  Checks, Failures, Asked: Integer;
  Folder: string;
  Maker: TMaker;
  Answer: TAnswer;
  Last: string;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  WriteLn('FAILED ', What);
end;

procedure CheckText(const Expected, Actual, What: string);
begin
  Check(Expected = Actual, Format('%s: expected "%s", got "%s"', [What, Expected,
    Copy(Actual, 1, 1500)]));
end;

procedure Has(const Part, Text, What: string);
begin
  Check(Pos(Part, Text) > 0, Format('%s: no "%s" in "%s"', [What, Part, Copy(Text, 1, 3000)]));
end;

procedure TScripted.Halt_(IsDone: Boolean);
begin
end;

procedure TScripted.Start(Request: TAiRequest);
var
  Text: string;
begin
  Inc(Asked);
  Last := Request.Messages[0].Text;
  Text := Answer(Request, Asked);
  if Copy(Text, 1, 1) = '!' then
    Fail(afOther, Copy(Text, 2, MaxInt))
  else if Copy(Text, 1, 1) = '#' then
    Fail(afRateLimit, Copy(Text, 2, MaxInt), 1800000000)
  else
  begin
    TellText(Text);
    Finish;
  end;
end;

function TMaker.Make(Owner: TComponent; Request: TAiRequest): TAiTurn;
begin
  Check(Request.IsPlain and (Request.Tools = nil), 'a job gives no tools');
  Result := TScripted.Create(Owner);
end;

procedure Run(Job: TAiJob);
var
  I: Integer;
begin
  Job.Start;
  for I := 1 to 500 do
    if Job.State = jsRunning then
      PumpTimers;
  Check(Job.State <> jsRunning, 'a job comes to an end');
end;

{ "word" becomes "WORD", and tags stay }
function Upper(const Text: string): string;
var
  I: Integer;
  InTag: Boolean;
begin
  Result := Text;
  InTag := False;
  for I := 1 to Length(Result) do
    if (Result[I] = '<') or (Result[I] = '&') then
      InTag := True
    else if (Result[I] = '>') or (Result[I] = ';') then
      InTag := False
    else if not InTag then
      Result[I] := UpCase(Result[I]);
end;

function Translated(Request: TAiRequest; const Skip: string): string;
var
  Data, Blocks, Reply, List, Item: TJson;
  I: Integer;
begin
  Data := FindJsonObject(Request.Messages[0].Text);
  Reply := TJson.CreateObject;
  List := TJson.CreateArray;
  Reply.Put('translations', List);
  Blocks := Member(Data, 'blocks');
  for I := 0 to Blocks.Count - 1 do
    if (Skip = '') or (Pos(Skip, TextOf(Member(Blocks[I], 'text'))) = 0) then
    begin
      Item := List.Add(TJson.CreateObject);
      Item.Put('id', TextOf(Member(Blocks[I], 'id')));
      Item.Put('text', Upper(TextOf(Member(Blocks[I], 'text'))));
    end;
  Result := 'Here it is:'#10 + Reply.ToText;
  Reply.Free;
  Data.Free;
end;

function Good(Request: TAiRequest; Number: Integer): string;
begin
  Result := Translated(Request, '');
end;

function AlwaysWithoutLink(Request: TAiRequest; Number: Integer): string;
begin
  Result := StringReplace(Translated(Request, ''), '<x1>', '', [rfReplaceAll]);
end;

function FirstWithoutOne(Request: TAiRequest; Number: Integer): string;
begin
  if Number = 1 then
    Result := Translated(Request, 'link')
  else
    Result := Translated(Request, '');
end;

function Limited(Request: TAiRequest; Number: Integer): string;
begin
  Result := '#limit';
end;

function Nonsense(Request: TAiRequest; Number: Integer): string;
begin
  Result := 'Done.';
end;

const
  Chapter = '<?xml version="1.0"?><!DOCTYPE html>'#10'<html xmlns="http://www.w3.org/1999/xhtml" ' +
    'lang="en"><head><title>x</title></head><body>'#10 +
    '  <h1 id="top">A title</h1>'#10 +
    '  <p class="a">See the <a href="x.html" id="l1">link</a> &amp; go.</p>'#10 +
    '  <p>12345</p>'#10 +
    '  <ol><li>one item</li></ol>'#10 +
    '  <table><tr><td>a cell</td></tr></table>'#10'</body></html>';

function MakeBook: TBytes;
var
  Book: TEpubBook;
begin
  Book := TEpubBook.Create(BlankEpub('My book', 'First chapter', EncodeDate(2026, 1, 2)));
  Book.SetSource(0, Chapter);
  Result := Book.Save(EncodeDate(2026, 1, 2));
  Book.Free;
end;

function FileOf(Book: TEpubBook; const Path: string): string;
var
  Data: TBytes;
begin
  Book.ReadFile(Path, Data);
  SetString(Result, PAnsiChar(@Data[0]), Length(Data));
end;

procedure TestStore;
var
  Store: TAiStore;
  Text: string;
begin
  Store := TAiStore.Create(Folder + 'store');
  Check(not Store.Read('a', Text), 'nothing is there at first');
  Check(Store.Size = 0, 'an empty store');
  Store.Write('a', '가나다');
  Check(Store.Read('a', Text) and (Text = '가나다'), 'what was written');
  Store.Write('a', 'other');
  Check(Store.Read('a', Text) and (Text = 'other'), 'written again');
  Check(Store.Size = 5, 'the size');
  Store.Clear;
  Check((Store.Size = 0) and not Store.Read('a', Text), 'cleared');
  Store.Free;
end;

procedure TestBook;
var
  Job: TBookTranslation;
  Store: TAiStore;
  Bytes, Made: TBytes;
  Book, Old: TEpubBook;
  Source: string;
begin
  Bytes := MakeBook;
  Store := TAiStore.Create(Folder + 'book');
  Old := TEpubBook.Create(Bytes);

  Answer := FirstWithoutOne;
  Asked := 0;
  Job := TBookTranslation.Create(nil, Maker.Make, Store, Bytes, 'fr', False, nil);
  Check(Job.Count = 1, 'one request is enough');
  Check(Job.KnownCount = 0, 'nothing is known');
  Run(Job);
  Check(Job.State = jsDone, 'the book is done');
  Check(Asked = 2, 'what was missing is asked again: ' + IntToStr(Asked));
  Check((Pos('link', Last) > 0) and (Pos('one item', Last) = 0), 'and only that');
  Check(Job.AnswerCount = Job.UnitCount, 'all has an answer');
  Check(Pos('12345', Last) = 0, 'numbers are not sent');
  Made := Job.Build(False, EncodeDate(2026, 3, 4));
  Book := TEpubBook.Create(Made);
  Source := Book.SourceOf(0);
  Has('<h1 id="top">A TITLE</h1>', Source, 'heading');
  Has('<p class="a">SEE THE <a href="x.html" id="l1">LINK</a> &amp; GO.</p>', Source, 'link');
  Has('<p>12345</p>', Source, 'numbers stay');
  Has('<td>A CELL</td>', Source, 'cell');
  Has('lang="fr"', Source, 'language of the chapter');
  CheckText('MY BOOK', Book.Title, 'title');
  CheckText('fr', Book.Language, 'language of the book');
  Check((Book.Identifier <> Old.Identifier) and (Copy(Book.Identifier, 1, 9) = 'urn:uuid:'),
    'an identifier of its own');
  Has(Old.Identifier + '</dc:source>', FileOf(Book, Book.PackagePath), 'and the old one');
  Has('2026-03-04T00:00:00Z', FileOf(Book, Book.PackagePath), 'the time');
  Has('CHAPTER', Book.Toc[0].Title, 'table of contents');
  Book.Free;

  Book := TEpubBook.Create(Job.Build(True, EncodeDate(2026, 3, 4)));
  Source := Book.SourceOf(0);
  Has('<h1 id="top">A title</h1>'#10'  <h1 lang="fr" xml:lang="fr" class="ieum-translation">' +
    'A TITLE</h1>', Source, 'both headings');
  Has('id="l1">link</a>', Source, 'the link as it was');
  Has('<a href="x.html">LINK</a>', Source, 'and one without its name');
  Has('<li>one item<br/><span class="ieum-translation" lang="fr" xml:lang="fr">ONE ITEM</span>' +
    '</li>', Source, 'both in one item');
  Has('<td>a cell<br/>', Source, 'both in one cell');
  CheckText('My book (MY BOOK)', Book.Title, 'both titles');
  Book.Free;
  Job.Free;

  { All is in the store now. }
  Asked := 0;
  Job := TBookTranslation.Create(nil, Maker.Make, Store, Bytes, 'fr', False, nil);
  Check((Job.Count = 0) and (Job.KnownCount = Job.UnitCount), 'known from before');
  Run(Job);
  Check((Asked = 0) and (Job.State = jsDone), 'nothing is asked');
  Job.Free;
  Job := TBookTranslation.Create(nil, Maker.Make, Store, Bytes, 'fr', False, nil, False);
  Check(Job.Count = 1, 'anew when that is wanted');
  Job.Free;
  Job := TBookTranslation.Create(nil, Maker.Make, Store, Bytes, 'ar', False, nil);
  Check(Job.Count = 1, 'another language is something else');
  Answer := Good;
  Run(Job);
  Book := TEpubBook.Create(Job.Build(False, EncodeDate(2026, 3, 4)));
  Has('dir="rtl"', Book.SourceOf(0), 'from right to left');
  Book.Free;
  Job.Free;

  { An easy version in the same language }
  Job := TBookTranslation.Create(nil, Maker.Make, Store, Bytes, 'en', True, nil);
  Run(Job);
  Has('easy version in English (en)', Last, 'asked for an easy version');
  Book := TEpubBook.Create(Job.Build(False, EncodeDate(2026, 3, 4)));
  CheckText('MY BOOK (Plain-language version)', Book.Title, 'the title says so');
  Book.Free;
  Job.Free;

  { A link that is lost: the block stays as it is. }
  Store.Clear;
  Answer := AlwaysWithoutLink;
  Asked := 0;
  Job := TBookTranslation.Create(nil, Maker.Make, Store, Bytes, 'fr', False, nil);
  Run(Job);
  Check(Asked = 3, 'asked twice more');
  Check(Job.AnswerCount = Job.UnitCount - 1, 'one is missing');
  Book := TEpubBook.Create(Job.Build(False, EncodeDate(2026, 3, 4)));
  Has('See the <a href="x.html" id="l1">link</a>', Book.SourceOf(0), 'the original stays');
  Book.Free;
  Job.Free;

  { A limit stops it, and it goes on later. }
  Store.Clear;
  Answer := Limited;
  Job := TBookTranslation.Create(nil, Maker.Make, Store, Bytes, 'fr', False, nil);
  Run(Job);
  Check((Job.State = jsStopped) and (Job.FailureKind = afRateLimit) and
    (Job.ResetsAt = 1800000000), 'stopped by a limit');
  Answer := Good;
  Run(Job);
  Check((Job.State = jsDone) and (Job.Failure = ''), 'and gone on');
  Job.Free;

  Store.Clear;
  Answer := Nonsense;
  Asked := 0;
  Job := TBookTranslation.Create(nil, Maker.Make, Store, Bytes, 'fr', False, nil);
  Run(Job);
  Check((Job.State = jsDone) and (Job.BadCount = 1) and (Asked = 3), 'an answer without any JSON');
  Job.Free;
  Old.Free;
  Store.Free;
end;

procedure TestPrompt;
var
  Text: string;
begin
  Text := TranslationPrompt(BookLanguage(FindBookLanguage('ko')), False);
  Has('into Korean (ko)', Text, 'prompt');
  Has('한국어로 옮길 때:', Text, 'rules for Korean');
  Check(Pos('%', Text) = 0, 'every name is filled in');
  Text := TranslationPrompt(BookLanguage(FindBookLanguage('zh-TW')), True);
  Has('easy version in Traditional Chinese (zh-TW)', Text, 'easy prompt');
  Check(Pos('한국어', Text) = 0, 'no rules for Korean');
  Check(HasLetters('1. 가') and HasLetters('é') and HasLetters('漢'), 'letters');
  Check(not HasLetters('12 — 34 … ※ 、。') and not HasLetters(''), 'no letters');
  Check(EstimateTokens('abcd가나') = 3, 'tokens');
end;

function Page(const Body: string): string;
begin
  Result := 'Sure.'#10'<page-content>'#10 + Body + #10'</page-content>';
end;

procedure Reads(const Body, Expected, What: string);
var
  Problem: string;
begin
  CheckText(Expected, ReadScanAnswer(Page(Body), '3', Problem), What);
  CheckText('', Problem, What + ', problem');
end;

procedure Refuses(const Text, Expected: string);
var
  Problem: string;
begin
  CheckText('', ReadScanAnswer(Text, '3', Problem), Expected + ' gives nothing');
  CheckText(Expected, Problem, 'problem');
end;

procedure TestAnswers;
var
  I: Integer;
  Loop: string;
begin
  Reads('# 제목'#10'본문 한 줄'#10'둘째 줄'#10#10'- 하나'#10'  - 둘', '# 제목'#10#10'본문 한 줄'#10 +
    '둘째 줄'#10#10'- 하나'#10'  - 둘', 'text');
  Reads('글[^1] 끝'#10#10'=== FOOTNOTES ==='#10'[^1]: 각주'#10'이어짐',
    '글[^3-1] 끝'#10#10'[^3-1]: 각주 이어짐', 'footnotes');
  Reads('<table><tr><th>a</th><th>b|c</th></tr>'#10'<tr><td>1</td></tr></table>',
    '| a | b\|c |'#10'| --- | --- |'#10'| 1 |  |', 'table');
  Reads('<table><tr><td colspan="2">a</td></tr></table>',
    '<table><tr><td colspan="2">a</td></tr></table>', 'table with a wide cell');
  Reads('$$'#10'x = 1'#10'$$ 다음', '$$'#10'x = 1'#10'$$'#10#10'다음', 'formula');
  Reads('[FIGURE: 그림 1. 흐름]'#10'글', '*[그림] 그림 1. 흐름*'#10#10'글', 'picture');
  Reads('[EMPTY PAGE]', '<!-- -->', 'an empty page');
  Loop := '';
  for I := 1 to 20 do
    Loop := Loop + '같은 말을 또 한다 ';
  Check(IsLoop(Loop), 'a loop');
  Check(not IsLoop('이 문장은 서로 다른 낱말로 이루어져 있어서 되풀이로 보이지 않아야 하고 그대로 남아야 한다.'),
    'no loop');
  Reads('좋은 글'#10#10 + Trim(Loop), '좋은 글', 'a loop goes');
  Refuses('no marks', 'missing-page-tags');
  Refuses(Page(''), 'empty');
  Refuses(Page('$$'#10'x'), 'unclosed-math');
  Refuses(Page('<table><tr><td>a'), 'unclosed-table');
  Refuses(Page('<table></table>'), 'bad-table');
  Refuses(Page('a'#10'=== FOOTNOTES ==='#10'b'), 'bad-footnotes');
  Refuses(Page(Trim(Loop)), 'repetition-only');
end;

function PageAnswer(Request: TAiRequest; Number: Integer): string;
begin
  Check((Length(Request.Messages[0].Images) = 1) and (Request.Messages[0].Images[0].Mime =
    'image/jpeg') and (Copy(Request.Messages[0].Images[0].Base64, 1, 4) = '/9j/'),
    'the page goes as a picture');
  if Number = 1 then
    Result := 'nothing'
  else
    Result := Page('쪽 ' + IntToStr(Number));
end;

procedure TestScans;
var
  Store: TAiStore;
  Doc: TPdfDocument;
  Job: TScanReading;
begin
  Store := TAiStore.Create(Folder + 'scan');
  Doc := TPdfDocument.CreateNew(300, 400);
  Answer := PageAnswer;
  Asked := 0;
  Job := TScanReading.Create(nil, Maker.Make, Store, Doc, TAiNumbers.Create(0));
  Run(Job);
  Check((Job.State = jsDone) and (Asked = 2), 'asked once more');
  Has('missing-page-tags', Last, 'and told why');
  CheckText('쪽 2'#10, Job.Text, 'the text of the pages');
  Job.Free;
  CheckText('쪽 2', KnownReading(Store, Doc, 0), 'known from now on');
  Job := TScanReading.Create(nil, Maker.Make, Store, Doc, TAiNumbers.Create(0));
  Check((Job.Count = 0) and (Job.KnownCount = 1) and (Job.ReadCount = 1), 'not asked again');
  Job.Free;
  Doc.Free;
  Store.Free;
end;

begin
  Application.Initialize;
  Folder := IncludeTrailingPathDelimiter(GetTempDir) + 'arti-office-jobs-' +
    IntToStr(GetProcessID) + PathDelim;
  ForceDirectories(Folder);
  Maker := TMaker.Create;
  TestStore;
  TestPrompt;
  TestBook;
  TestAnswers;
  TestScans;
  Maker.Free;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
