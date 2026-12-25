{ Tests of the pages of the EPUB editor, without a screen: typing, the mouse, the keys, the
  clipboard, links, the preview and paper. Build with VCL_HEADLESS defined; see run.sh. With a
  folder as the parameter, what is drawn is written there as pictures, and with books behind it
  these are gone through too. }
program EpubViewTests;

{$mode delphi}{$H+}

uses
  {$ifdef UNIX} cwstring, {$endif}
  Classes, SysUtils, Types, System.UITypes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Clipbrd, Vcl.VectorGraphics, Office.Epub.Chapter,
  Office.Epub.Book, Office.Epub.Layout, Office.EpubView, Office.Word.Fonts,
  Office.Slide.Picture;

type
  TEvents = class
    Changes, Pages: Integer;
    Link, Refusal: string;
    procedure Changed(Sender: TObject);
    procedure Paged(Sender: TObject);
    procedure Linked(Sender: TObject; const Address: string);
    procedure Refused(Sender: TObject; const Text: string);
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  View: TEpubView;
  Events: TEvents;
  OutFolder: string;

procedure TEvents.Changed(Sender: TObject);
begin
  Inc(Changes);
end;

procedure TEvents.Paged(Sender: TObject);
begin
  Inc(Pages);
end;

procedure TEvents.Linked(Sender: TObject; const Address: string);
begin
  Link := Address;
end;

procedure TEvents.Refused(Sender: TObject; const Text: string);
begin
  Refusal := Text;
end;

procedure Check(Condition: Boolean; const What: string);
begin
  Inc(Checks);
  if Condition then Exit;
  Inc(Failures);
  if Failures < 40 then
    WriteLn('FAILED ', What);
end;

procedure CheckText(const Expected, Actual, What: string);
begin
  Check(Expected = Actual, Format('%s: expected "%s", got "%s"', [What, Expected, Actual]));
end;

function Widget: THeadlessWidget;
begin
  Result := View.Widget as THeadlessWidget;
end;

procedure Press(Key: Word; Shift: TShiftState = []);
begin
  Widget.Host.KeyDown(Key, Shift);
end;

procedure Enter(const Text: string);
begin
  Widget.Host.TextInput(Text);
end;

procedure Click(X, Y: Integer; Shift: TShiftState = []);
begin
  Widget.Host.MouseDown(mbRight, [ssRight], 5000, 5000);
  Widget.Host.MouseUp(mbRight, [], 5000, 5000);
  Widget.Host.MouseDown(mbLeft, [ssLeft] + Shift, X, Y);
  Widget.Host.MouseUp(mbLeft, Shift, X, Y);
end;

function Text(Block: Integer): string;
begin
  Result := View.Book.Tree(View.Chapter).PlainText(Block, True);
end;

function Count: Integer;
begin
  Result := Length(View.Book.Tree(View.Chapter).Blocks);
end;

function Caret: string;
begin
  Result := Format('%d:%d', [View.Caret.Block, View.Caret.Offset]);
end;

procedure Select(Block, From, Till: Integer);
begin
  View.Select(EpubPlace(View.Chapter, Block, From), EpubPlace(View.Chapter, Block, Till));
end;

function Drawn: string;
var
  Canvas: TSvgCanvas;
begin
  Canvas := TSvgCanvas.Create(View.Width, View.Height);
  try
    View.Draw(Canvas, nil, View.Width, View.Height);
    Result := Canvas.Content;
  finally
    Canvas.Free;
  end;
end;

procedure Keep(const Name: string);
var
  List: TStringList;
begin
  if OutFolder = '' then Exit;
  List := TStringList.Create;
  try
    List.Text := Drawn;
    List.SaveToFile(OutFolder + '/' + Name + '.svg');
  finally
    List.Free;
  end;
end;

{ A book with two chapters }
procedure Open(const First: string; const Second: string = '<p>둘째 장</p>');
var
  Book: TNewBook;
begin
  Book := Default(TNewBook);
  Book.Title := '시험';
  Book.Language := 'ko';
  Book.Identifier := 'urn:uuid:1';
  SetLength(Book.Chapters, 2);
  Book.Chapters[0].Title := '하나';
  Book.Chapters[0].Body := First;
  Book.Chapters[1].Title := '둘';
  Book.Chapters[1].Body := Second;
  View.IsPreview := False;
  View.LoadFromBytes(BuildEpub(Book, EncodeDate(2026, 1, 2)));
  View.Scale := 1;
  View.SetFocus;
  Clipboard.AsText := '';
end;

{ Where the blocks of the given body begin: some books get a heading of their own. }
procedure TestTyping;
var
  R: TRect;
begin
  Open('<p>가나다</p><p>라마바</p>');
  Check(Count = 2, 'two paragraphs');
  CheckText('0:0', Caret, 'at the beginning');
  Press(vkEnd);
  CheckText('0:9', Caret, 'at the end');
  Enter('AB');
  CheckText('가나다AB', Text(0), 'typed');
  Check(View.Book.Modified, 'changed');
  R := View.CaretRect(View.Caret);
  Enter(' ');
  Check(View.CaretRect(View.Caret).Left > R.Left, 'a space at the end is seen');
  Enter(' ');
  CheckText('가나다AB ' + UTF8Encode(WideString(WideChar($A0))), Text(0), 'and the second one stays one');
  Press(vkBack);
  Press(vkBack);
  CheckText('가나다AB', Text(0), 'both are gone');
  Press(vkReturn);
  Enter('새 문단');
  Check(Count = 3, 'a new paragraph');
  CheckText('새 문단', Text(1), 'with its text');
  Press(vkReturn, [ssShift]);
  Enter('줄');
  CheckText('새 문단'#10'줄', Text(1), 'a new line in it');
  Press(vkHome, [ssMeta]);
  Press(vkDown);
  Press(vkHome);
  CheckText('1:0', Caret, 'at the beginning of the second one');
  Press(vkBack);
  CheckText('가나다AB새 문단'#10'줄', Text(0), 'put together');
  CheckText('0:11', Caret, 'where they meet');
  Press(vkDelete);
  CheckText('가나다AB 문단'#10'줄', Text(0), 'the letter behind');
  while View.Book.CanUndo do
    Press(Ord('Z'), [ssMeta]);
  CheckText('가나다', Text(0), 'all taken back');
  Check(not View.Book.Modified, 'as it was');
  Press(Ord('Z'), [ssMeta, ssShift]);
  CheckText('가나다AB', Trim(Copy(Text(0), 1, 11)), 'and what was typed in one go is there again');
  Press(vkEnd);
  Press(vkBack);
  Press(vkBack);
  R := View.CaretRect(View.Caret);
  Widget.Host.TextComposition('하');
  CheckText('가나다AB', Text(0), 'letters that are put together are not in the book');
  Check(View.CaretRect(View.Caret).Left > R.Left, 'the caret is behind them');
  Check(Pos('하', Drawn) > 0, 'they are drawn');
  Enter('한');
  CheckText('가나다AB한', Text(0), 'then they are in it');
  { An empty paragraph }
  Press(vkReturn);
  Widget.Host.TextComposition('ㄱ');
  Check(Pos('ㄱ', Drawn) > 0, 'also in an empty paragraph');
  Enter('가');
  CheckText('가', Text(1), 'and there');
end;

procedure TestSelection;
var
  I: Integer;
begin
  Open('<p>하나 <b>둘</b> 셋</p><p>넷<br/>다섯</p><ul><li>항목</li></ul><p>끝</p>');
  Select(0, 7, 10);
  Press(Ord('C'), [ssMeta]);
  CheckText('둘', Clipboard.AsText, 'copied');
  View.ToggleMark(True);
  CheckText('하나 둘 셋', View.Book.Tree(0).Notation(0), 'not bold');
  View.ToggleMark(False);
  CheckText('하나 <i>둘</i> 셋', View.Book.Tree(0).Notation(0), 'italic');
  View.SelectAll;
  CheckText('하나 둘 셋'#10'넷'#10'다섯'#10'항목'#10'끝', View.SelectedText, 'all of the text');
  View.Select(EpubPlace(0, 0, 7), EpubPlace(0, 1, 4));
  Press(vkBack);
  CheckText('하나 다섯', Text(0), 'from one paragraph into the next');
  CheckText('0:7', Caret, 'the caret is where it began');
  View.Undo;
  CheckText('하나 둘 셋', Text(0), 'taken back in one step');
  Check(Count = 4, 'with all paragraphs');
  Clipboard.AsText := '첫 줄'#13#10'<둘째> & 줄';
  Select(3, 0, 3);
  Press(Ord('V'), [ssMeta]);
  CheckText('첫 줄', Text(3), 'pasted');
  CheckText('<둘째> & 줄', Text(4), 'in two paragraphs');
  View.Undo;
  CheckText('끝', Text(3), 'and taken back');
  View.SelectAll;
  Press(vkDelete);
  Check(Trim(Text(0)) = '', 'all is gone');
  for I := 1 to 3 do
    Enter('가');
  CheckText('가가가', Text(0), 'and it can be written on');
  View.ReadOnly := True;
  Enter('x');
  Press(vkBack);
  CheckText('가가가', Text(0), 'only to be read');
  View.ReadOnly := False;
end;

procedure TestKeys;
var
  R: TRect;
  Before: TEpubPlace;
  I, Steps: Integer;
  Long: string;
begin
  Long := '';
  for I := 1 to 60 do
    Long := Long + 'word' + IntToStr(I) + ' 한글 낱말, ';
  Open('<h1>제목</h1><p>'#10'  ' + Long + #10'</p><table><tr><td>가</td><td>나</td></tr><tr>' +
    '<td>다</td><td>라</td></tr></table><p>끝</p>');
  Press(vkDown);
  Check(View.Caret.Block = 1, 'one line down');
  Before := View.Caret;
  Press(vkDown);
  Check((View.Caret.Block = 1) and (View.Caret.Offset > Before.Offset + 20), 'the next line');
  Press(vkUp);
  CheckText(Format('1:%d', [Before.Offset]), Caret, 'and back');
  Press(vkEnd);
  R := View.CaretRect(View.Caret);
  Check(R.Left > 600, 'at the end of the line');
  Check(R.Top = View.CaretRect(Before).Top, 'and still in it');
  { Every place can be reached, and the way back is the same. }
  View.Select(EpubPlace(0, 0, 0), EpubPlace(0, 0, 0));
  Steps := 0;
  repeat
    Before := View.Caret;
    Press(vkRight);
    Inc(Steps);
  until ((Before.Block = View.Caret.Block) and (Before.Offset = View.Caret.Offset)) or
    (Steps > 5000);
  CheckText('6:3', Caret, 'the last place');
  I := 0;
  repeat
    Before := View.Caret;
    Press(vkLeft);
    Inc(I);
  until ((Before.Block = View.Caret.Block) and (Before.Offset = View.Caret.Offset)) or
    (I > 5000);
  Check(I = Steps, 'as many steps back');
  { Cells }
  View.Select(EpubPlace(0, 3, 0), EpubPlace(0, 3, 0));
  Press(vkDown);
  Check(View.Caret.Block = 5, 'the cell below');
  Press(vkUp);
  Check(View.Caret.Block = 3, 'the cell above');
  Press(vkReturn);
  CheckText(#10'나', Text(3), 'a cell gets another line');
  View.Undo;
  Select(5, 0, 0);
  Press(vkBack);
  Check(Events.Refusal <> '', 'cells are not put together');
  CheckText('라', Text(5), 'and nothing changed');
  Press(vkEnd, [ssMeta]);
  CheckText('6:3', Caret, 'the end of the chapter');
end;

procedure TestMouse;
var
  R: TRect;
  I: Integer;
begin
  Open('<p>first second third</p><p><a href="chapter-2.xhtml">안</a> <a href="https://a.b/c">밖</a>' +
    ' <a href="file:///etc">x</a></p>');
  for I := 0 to 18 do
  begin
    R := View.CaretRect(EpubPlace(0, 0, I));
    Click(R.Left, (R.Top + R.Bottom) div 2);
    CheckText(Format('0:%d', [I]), Caret, 'a click');
  end;
  R := View.CaretRect(EpubPlace(0, 0, 8));
  Widget.Host.MouseDown(mbLeft, [ssLeft], R.Left, R.Top + 5);
  Widget.Host.MouseUp(mbLeft, [], R.Left, R.Top + 5);
  Widget.Host.MouseDown(mbLeft, [ssLeft], R.Left, R.Top + 5);
  Widget.Host.MouseUp(mbLeft, [], R.Left, R.Top + 5);
  CheckText('second', Trim(View.SelectedText), 'two clicks take a word');
  R := View.CaretRect(EpubPlace(0, 1, 4));
  Events.Link := '';
  Click(R.Left + 4, R.Top + 8, [ssMeta]);
  CheckText('https://a.b/c', Events.Link, 'a link');
  View.Chapter := 0;
  View.FollowLink('https://a.b/c');
  CheckText('https://a.b/c', Events.Link, 'out of the book');
  Events.Link := '';
  View.FollowLink('file:///etc');
  View.FollowLink('javascript:alert(1)');
  CheckText('', Events.Link, 'but not to files or scripts');
end;

procedure TestPreview;
var
  Body: string;
  I, Last: Integer;
  Prefs: TEpubPrefs;
begin
  Body := '<h1 id="top">제목</h1>';
  for I := 1 to 80 do
    Body := Body + Format('<p id="p%d">%d번째 문단입니다. 쪽을 넘겨 가며 읽는 글을 적습니다.</p>',
      [I, I]);
  Open(Body);
  Keep('edit');
  View.GoToTarget(0, 'p70');
  Check(View.ScrollY > 500, 'a target further down');
  Check(View.Caret.Block = 70, 'with the caret');
  View.Device := edPhone;
  View.IsPreview := True;
  Check(View.PageCount > 3, 'pages');
  Check(View.Page > 2, 'the page with the caret');
  Keep('phone');
  View.Page := 0;
  Check(Pos('제목', Drawn) > 0, 'the first page');
  Last := View.PageCount;
  for I := 1 to Last do
    Press(vkRight);
  Check((View.Chapter = 1) and (View.Page = 0), 'on into the next chapter');
  Press(vkLeft);
  Check((View.Chapter = 0) and (View.Page = Last - 1), 'and back to the last page');
  Prefs := View.Prefs;
  Prefs.FontScale := 1.5;
  Prefs.Theme := etDark;
  View.Prefs := Prefs;
  Check(View.PageCount > Last, 'larger letters need more pages');
  Keep('dark');
  View.Prefs := DefaultPrefs;
  Enter('x');
  Check(not View.Book.Modified, 'nothing is written there');
  View.IsPreview := False;
  Check(View.PreparePrint(794, 1123) > 2, 'paper');
  View.EndPrint;
end;

procedure TestFind;
var
  Hits: TEpubHits;
begin
  Open('<p>하나 둘</p><p>둘 셋</p>', '<p>셋 둘</p>');
  Hits := View.Book.Find('둘', False, False);
  Check(Length(Hits) = 3, 'found');
  View.ShowHit(Hits[2]);
  Check(View.Chapter = 1, 'in the other chapter');
  CheckText('둘', View.SelectedText, 'and selected');
  Check(View.Book.ReplaceAll('둘', '2', False, False) = 3, 'replaced');
  View.Undo;
  CheckText('셋 둘', View.Book.Tree(1).PlainText(0), 'and taken back at once');
end;

procedure TestFiles;
var
  Name: string;
begin
  View.NewDocument;
  Check(Count > 0, 'a new book');
  Name := GetTempDir + 'ieum-epub-view.epub';
  Press(vkEnd, [ssMeta]);
  Enter('적은 글');
  View.SaveToFile(Name);
  Check(not View.Book.Modified, 'saved');
  View.NewDocument;
  View.LoadFromFile(Name);
  Check(Pos('적은 글', View.Book.Text) > 0, 'and read again');
  DeleteFile(Name);
end;

{ Words are measured and drawn in the font that is there for their letters. }
procedure TestFonts;
var
  Names: TStringList;
  Metrics: TScreenMetrics;
  Layout: TEpubLayout;
  Flow: TEpubFlow;
  I, K: Integer;
  Prefs: TEpubPrefs;
  HasKorean, HasLatin: Boolean;
begin
  View.NewDocument;
  Press(vkEnd, [ssMeta]);
  Enter('한글과 letters 함께');
  View.ToggleMark(True);
  Names := TStringList.Create;
  Metrics := TScreenMetrics.Create;
  Layout := TEpubLayout.Create(View.Book, Metrics);
  Flow := nil;
  try
    Names.CommaText := '"Apple SD Gothic Neo","AppleMyungjo","Arial","Times New Roman"';
    ScreenFonts := Names;
    Prefs := DefaultPrefs;
    Prefs.Family := 'Times New Roman';
    Flow := Layout.Place(0, 500, Prefs);
    HasKorean := False;
    HasLatin := False;
    for I := 0 to Flow.LineCount - 1 do
      for K := 0 to High(Flow.Lines[I].Runs) do
        with Flow.Lines[I].Runs[K] do
        begin
          if Pos('함께', Text) > 0 then
          begin
            CheckText('AppleMyungjo', Style.Font, 'the font of Korean letters');
            HasKorean := True;
          end;
          if Pos('letters', Text) > 0 then
          begin
            CheckText('Times New Roman', Style.Font, 'the font of the others');
            HasLatin := True;
          end;
          Check(Abs(Metrics.Measure(Text, Style) - Width) < 0.1, 'as wide as it is drawn');
        end;
    Check(HasKorean and HasLatin, 'both are there');
  finally
    ScreenFonts := nil;
    Flow.Free;
    Layout.Free;
    Metrics.Free;
    Names.Free;
  end;
end;

procedure TestBook(const Name: string);
var
  I, K, Page: Integer;
  Time: QWord;
  Place: TEpubPlace;
  R: TRect;
  Slowest: QWord;
begin
  View.IsPreview := False;
  View.LoadFromFile(Name);
  Slowest := 0;
  for I := 0 to View.Book.ChapterCount - 1 do
  begin
    Time := GetTickCount64;
    View.Chapter := I;
    Drawn;
    if GetTickCount64 - Time > Slowest then
      Slowest := GetTickCount64 - Time;
    for K := 0 to 20 do
    begin
      if Count = 0 then Break;
      Place := EpubPlace(I, Random(Count), 0);
      Place.Offset := Random(Length(Text(Place.Block)) + 1);
      R := View.CaretRect(Place);
      Check(R.Bottom > R.Top, Format('%s: a place for the caret %d %d %d', [ExtractFileName(Name),
        I, Place.Block, Place.Offset]));
    end;
  end;
  View.Chapter := View.Book.ChapterCount div 2;
  Keep(ChangeFileExt(ExtractFileName(Name), ''));
  if (Count > 0) and (View.Book.WhyLocked(View.Chapter) = '') then
  begin
    Time := GetTickCount64;
    Press(vkEnd, [ssMeta]);
    for K := 1 to 10 do
      Enter('가');
    WriteLn(ExtractFileName(Name), ': slowest chapter ', Slowest, ' ms, ten letters ',
      GetTickCount64 - Time, ' ms');
    Check(View.Book.Modified, 'typed');
  end;
  View.Device := edReader;
  View.IsPreview := True;
  Page := View.Page;
  Keep(ChangeFileExt(ExtractFileName(Name), '') + '-page');
  View.TurnPage(1);
  Check((View.Page <> Page) or (View.PageCount = 1) or (Page = View.PageCount - 1), 'turned');
end;

var
  I: Integer;
begin
  OutFolder := ParamStr(1);
  Form := TForm.CreateNew(nil);
  Events := TEvents.Create;
  try
    Form.SetBounds(0, 0, 900, 700);
    View := TEpubView.Create(Form);
    View.Parent := Form;
    View.SetBounds(0, 0, 900, 700);
    View.OnChange := Events.Changed;
    View.OnPage := Events.Paged;
    View.OnLink := Events.Linked;
    View.OnRefuse := Events.Refused;
    Form.Show;
    TestTyping;
    TestSelection;
    TestKeys;
    TestMouse;
    TestPreview;
    TestFind;
    TestFiles;
    TestFonts;
    for I := 2 to ParamCount do
      TestBook(ParamStr(I));
    Check(Events.Changes > 0, 'the events');
  finally
    Form.Free;
    Events.Free;
  end;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
