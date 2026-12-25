{ Tests of the pages of the Word editor, without a screen: where Word ends its pages, typing, the
  mouse, the keys, tables, pictures, headers and files. Build with VCL_HEADLESS defined; see
  run.sh. The parameter is the folder of the repository. With a second one, the pages are written
  there as pictures. }
program WordViewTests;

{$mode delphi}{$H+}

uses
  Classes, SysUtils, Types, System.UITypes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Clipbrd, Vcl.VectorGraphics, Office.Json, Office.Word.Types,
  Office.Word.Document, Office.Word.Tables, Office.Word.Lines, Office.Word.Pages,
  Office.Word.Fonts, Office.WordView;

type
  TEvents = class
    Changes, Zooms: Integer;
    Link: string;
    procedure Changed(Sender: TObject);
    procedure Zoomed(Sender: TObject);
    procedure Linked(Sender: TObject; const Address: string);
    function Measure(const Pen: TWordPen; const Text: string): Double;
  end;

var
  Checks, Failures: Integer;
  Form: TForm;
  View: TWordView;
  Events: TEvents;
  Root, OutFolder: string;

procedure TEvents.Changed(Sender: TObject);
begin
  Inc(Changes);
end;

procedure TEvents.Zoomed(Sender: TObject);
begin
  Inc(Zooms);
end;

procedure TEvents.Linked(Sender: TObject; const Address: string);
begin
  Link := Address;
end;

{ About as wide as the letters of usual fonts, since there are no fonts here }
function TEvents.Measure(const Pen: TWordPen; const Text: string): Double;

  function Advance(Code: LongWord): Double;
  begin
    if IsHangul(Code) or (Code >= $3000) and (Code <= $30FF) or
      (Code >= $3400) and (Code <= $9FFF) or (Code >= $F900) and (Code <= $FAFF) or
      (Code >= $FF00) and (Code <= $FF60) then
      Exit(1);
    if Code > 127 then
      Exit(0.52);
    if Pos(Chr(Code), 'iIlj.,:;''!|') > 0 then
      Exit(0.28);
    if Pos(Chr(Code), ' ftr') > 0 then
      Exit(0.32);
    if Pos(Chr(Code), 'mwMW') > 0 then
      Exit(0.82);
    Result := 0.52;
  end;

var
  At: Integer;
begin
  Result := 0;
  At := 1;
  while At <= Length(Text) do
  begin
    Result := Result + Advance(CodePointAt(Text, At));
    Inc(At, CharLength(Text, At));
  end;
  Result := Result * Pen.Size * 0.95;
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

function Text(Para: Integer): string;
begin
  Result := View.Document.Story.Text(Para);
end;

function Caret: string;
begin
  Result := Format('%d:%d', [View.Document.Caret.Para, View.Document.Caret.Offset]);
end;

procedure Start;
begin
  View.NewDocument;
  View.Pages.Liner.OnMeasure := Events.Measure;
  View.Scale := 1;
  View.SetFocus;
  Clipboard.AsText := '';
end;

procedure Open(const Name: string);
begin
  View.LoadFromFile(Root + '/' + Name);
  View.Pages.Liner.OnMeasure := Events.Measure;
  View.Scale := 1;
end;

function PointOf(Para, Offset: Integer): TPoint;
var
  R: TRect;
begin
  R := View.CaretRect(WordPlace(Para, Offset));
  Result := Point(R.Left, (R.Top + R.Bottom) div 2);
end;

procedure Drag(P, Q: TPoint; Shift: TShiftState = []; Button: TMouseButton = mbLeft);
begin
  Widget.Host.MouseDown(Button, [ssLeft] + Shift, P.X, P.Y);
  Widget.Host.MouseMove([ssLeft] + Shift, (P.X + Q.X) div 2, (P.Y + Q.Y) div 2);
  Widget.Host.MouseMove([ssLeft] + Shift, Q.X, Q.Y);
  Widget.Host.MouseUp(Button, Shift, Q.X, Q.Y);
end;

procedure Click(P: TPoint; Shift: TShiftState = []);
begin
  { So that it is not the second click of the one before }
  Widget.Host.MouseDown(mbLeft, [ssLeft], 5000, 5000);
  Widget.Host.MouseUp(mbLeft, [], 5000, 5000);
  Sleep(1);
  Drag(P, P, Shift);
end;

function Drawn: string;
var
  Canvas: TSvgCanvas;
begin
  Canvas := TSvgCanvas.Create(View.Width, View.Height);
  try
    View.Draw(Canvas, View.Width, View.Height);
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

{ The pages that Word has for these documents }
procedure TestPages;
const
  Folder = 'apps/docs/tests/pagination-corpus/';
  { A page here may begin a paragraph earlier or later: without fonts the lines are not exactly
    as long. }
  Starts: array[0..14] of string = ('01-simple-english', '02-chinese-long-docgrid',
    '03-mixed-lang', '04-headings-keepnext', '05-long-table', '07-page-breaks',
    '08-multi-section-paper', '10-cn-official-doc', '11-multi-tables', '12-orphan-heading',
    '14-chinese-no-docgrid', '16-numbered-list', '18-page-break-before', '19-oversized-table',
    '21-continuous-section');
var
  List: TStringList;
  All, Pages: TJson;
  I, J, K: Integer;
  Name, First, Wanted: string;
  Item: TWordItem;
  HasStarts: Boolean;
begin
  List := TStringList.Create;
  All := nil;
  try
    List.LoadFromFile(Root + '/' + Folder + 'baseline-word.json');
    All := TJson.Parse(List.Text);
    Check(All.Count > 20, 'there are pages to compare');
    for I := 0 to All.Count - 1 do
    begin
      Name := All.Keys[I];
      { Word was not asked about some of them. }
      if Member(All[I], 'pages').AsNumber = 0 then Continue;
      Open(Folder + 'docx/' + Name + '.docx');
      Check(View.PageCount = Round(Member(All[I], 'pages').AsNumber),
        Format('%s has %d pages', [Name, View.PageCount]));
      Check(Drawn <> '', Name + ' is drawn');
      Keep(Name);
      HasStarts := False;
      for J := 0 to High(Starts) do
        HasStarts := HasStarts or (Starts[J] = Name);
      if not HasStarts then Continue;
      Pages := Member(All[I], 'pageStarts');
      for J := 0 to View.PageCount - 1 do
      begin
        First := '';
        for K := 0 to View.Pages[J].Items.Count - 1 do
        begin
          Item := View.Pages[J].Items[K];
          if (Item.Kind = wiLine) and (First = '') then
            First := Trim(Copy(Item.Story.Text(Item.Para),
              Item.Layout.Lines[Item.Line].First + 1, MaxInt));
        end;
        { Word gives the sign of a list first, and spaces around numbers. }
        First := StringReplace(First, ' ', '', [rfReplaceAll]);
        Wanted := StringReplace(TextOf(Pages[J]), ' ', '', [rfReplaceAll]);
        Check((Wanted = '') or (Pos(Copy(First, 1, 20), Wanted) > 0) or
          (Pos(Copy(Wanted, 1, 20), First) > 0), Format('%s page %d begins with "%s", not "%s"',
          [Name, J + 1, Copy(First, 1, 40), Wanted]));
      end;
    end;
  finally
    All.Free;
    List.Free;
  end;
end;

procedure TestLooks;
var
  Page, I: Integer;
  Lowest, Line: Double;
  Item: TWordItem;
  Names, Others: TStringList;
begin
  Check(WordHighlight('yellow', clNone) = clYellow, 'a highlight with a name');
  Check(WordHighlight('darkBlue', clNone) = TColor($800000), 'a dark highlight');
  Check(WordHighlight('none', clNone) = clNone, 'no highlight');
  Open('packages/docx2hwp/tests/fixtures/notice.docx');
  Check(Pos('FFFF00', UpperCase(Drawn)) > 0, 'the highlight is drawn');

  { A table that goes on ends with a line on every page. }
  Open('packages/docx2hwp/tests/fixtures/markdown-tables.docx');
  Check(View.PageCount > 1, 'the tables have pages');
  for Page := 0 to View.PageCount - 1 do
  begin
    Lowest := 0;
    Line := 0;
    for I := 0 to View.Pages[Page].Items.Count - 1 do
    begin
      Item := View.Pages[Page].Items[I];
      if Item.Kind = wiCell then
        Lowest := Item.Y + Item.Height
      else if (Item.Kind = wiRule) and (Item.Height = 0) then
        Line := Item.Y;
    end;
    if Lowest > 0 then
      Check(Abs(Lowest - Line) < 0.01, Format('the last row of page %d has a line', [Page + 1]));
  end;

  { What stands before the text hides the text below it. }
  Open('packages/docx-engine/tests/fixtures/truths/anchor-align-origin/probe.docx');
  Check(View.PageCount > 0, 'it has pages');
  Lowest := 0;
  for I := 0 to View.Pages[0].Items.Count - 1 do
    if (View.Pages[0].Items[I].Kind = wiDrawing) and View.Pages[0].Items[I].IsInFront then
      Lowest := Lowest + 1;
  Check(Lowest > 0, 'drawings before the text');
  Keep('front');

  Names := TStringList.Create;
  try
    Names.CommaText := '"Apple SD Gothic Neo","AppleMyungjo","Arial","Caladea","Carlito GO",' +
      '"PingFang SC","Pretendard","Times New Roman"';
    ScreenFonts := Names;
    Check(ScreenFont('Calibri') = 'Carlito GO', 'Calibri');
    Check(ScreenFont('times new roman') = 'Times New Roman', 'a font that is there');
    Check(ScreenFont('Malgun Gothic') = 'Apple SD Gothic Neo', 'Malgun Gothic');
    Check(ScreenFont('맑은 고딕') = 'Apple SD Gothic Neo', 'the same in Korean');
    Check(ScreenFont('함초롬바탕') = 'AppleMyungjo', 'a serif font in Korean');
    Check(ScreenFont('Nobody Knows') = 'Arial', 'an unknown font');
    Check(ScreenFont('Nobody Knows', wfKorean) = 'Apple SD Gothic Neo', 'unknown and Korean');
    Check(ScreenFont('Calibri', wfChinese) = 'PingFang SC', 'Chinese letters in Calibri');
    Check(ScreenFont('MS Mincho', wfKorean) = 'AppleMyungjo', 'Korean letters in MS Mincho');
    Check(ScreenFont('Yu Gothic', wfKorean) = 'Apple SD Gothic Neo', 'and in Yu Gothic');
    Check(ScreenFont('Pretendard', wfKorean) = 'Pretendard', 'a Korean font that is there');
    Check(ScreenFont('等线', wfChinese) = 'PingFang SC', 'a Chinese font');
    Others := TStringList.Create;
    try
      Others.Add('Arial');
      ScreenFonts := Others;
      Check(ScreenFont('Calibri') = 'Arial', 'Calibri with other fonts');
    finally
      ScreenFonts := Names;
      Others.Free;
    end;
  finally
    ScreenFonts := nil;
    Names.Free;
  end;
end;

procedure TestTyping;
var
  R: TRect;
begin
  Start;
  Check(View.PageCount = 1, 'a new document has a page');
  Enter('Hello');
  Enter(' world');
  CheckText('Hello world', Text(0), 'typing');
  CheckText('0:11', Caret, 'the caret is behind it');
  Press(vkReturn);
  Enter('Second');
  CheckText('Second', Text(1), 'Return begins a paragraph');
  Press(vkHome);
  CheckText('1:0', Caret, 'Home');
  Press(vkUp);
  CheckText('0:0', Caret, 'up');
  Press(vkEnd);
  CheckText('0:11', Caret, 'End');
  Press(vkLeft, [ssAlt]);
  CheckText('0:6', Caret, 'Option goes over words');
  Press(vkBack);
  CheckText('Helloworld', Text(0), 'Backspace');
  Press(Ord('Z'), [ssMeta]);
  CheckText('Hello world', Text(0), 'undo');
  Press(Ord('Z'), [ssMeta, ssShift]);
  CheckText('Helloworld', Text(0), 'redo');
  Press(vkDown, [ssMeta]);
  CheckText('1:6', Caret, 'to the end');
  Press(vkReturn, [ssShift]);
  Enter('x');
  CheckText('Second'#10'x', Text(1), 'Shift+Return breaks the line');
  Press(vkUp);
  CheckText('1:1', Caret, 'up to the line above');
  Press(vkDown);
  CheckText('1:8', Caret, 'and down');
  Press(vkReturn, [ssMeta]);
  Enter('next');
  Check(View.PageCount = 2, 'Command+Return begins a page');
  Check(View.CurrentPage = 1, 'and the caret is on it');
  { Hangul that is still being put together is seen, but not in the document. }
  R := View.CaretRect(View.Document.Caret);
  Widget.Host.TextComposition('ㅎ');
  Check(Pos('ㅎ', Drawn) > 0, 'the letter is seen');
  Check(View.CaretRect(View.Document.Caret).Left > R.Left, 'the caret is behind it');
  CheckText('next', Text(View.Document.Caret.Para), 'it is not in the document');
  Widget.Host.TextComposition('');
  Enter('한');
  CheckText('next한', Text(View.Document.Caret.Para), 'the whole letter is');
  Press(Ord('A'), [ssMeta]);
  Press(vkDelete);
  CheckText('', Text(0), 'all is gone');
  Check(View.Document.Story.Count = 1, 'one paragraph is left');
end;

procedure TestMouse;
var
  P, Q: TPoint;
begin
  Start;
  Enter('one two three');
  Press(vkReturn);
  Enter('four five six');
  Click(PointOf(0, 4));
  CheckText('0:4', Caret, 'a click');
  P := PointOf(0, 5);
  Click(P);
  Drag(P, P);
  CheckText('two', View.Document.SelectedText, 'two clicks select a word');
  Drag(P, P);
  CheckText('one two three', View.Document.SelectedText, 'three a paragraph');
  Click(PointOf(0, 0));
  Drag(PointOf(0, 4), PointOf(1, 4));
  CheckText('two three'#10'four', View.Document.SelectedText, 'the mouse is pulled');
  Check(Pos('#C5C9F2', Drawn) > 0, 'what is selected is colored');
  Keep('selection');
  Click(PointOf(1, 5));
  Click(PointOf(1, 9), [ssShift]);
  CheckText('five', View.Document.SelectedText, 'Shift and a click');
  { Links }
  View.Document.Select(WordPlace(0, 0), WordPlace(0, 3));
  View.Document.InsertLink('https://example.com/', '');
  P := PointOf(0, 1);
  Click(P, [ssMeta]);
  CheckText('https://example.com/', Events.Link, 'a link');
  { Zoom }
  Q := PointOf(1, 4);
  View.Scale := 2;
  Check(Events.Zooms > 0, 'the zoom is told');
  Check(PointOf(1, 4).X > Q.X, 'the text is larger');
  Click(PointOf(1, 4));
  CheckText('1:4', Caret, 'the mouse finds the place');
  View.ZoomToWidth;
  Check(View.Scale > 0.5, 'as wide as the window');
  View.Scale := 1;
end;

procedure TestScrolling;
var
  I: Integer;
begin
  Start;
  for I := 1 to 120 do
  begin
    Enter('line ' + IntToStr(I));
    Press(vkReturn);
  end;
  Check(View.PageCount >= 3, 'the text goes over pages');
  Check(View.ScrollY > 1000, 'the caret stays in sight');
  Check(View.CurrentPage = View.PageCount - 1, 'on the last page');
  Press(vkUp, [ssMeta]);
  Check(View.ScrollY < 100, 'back at the start');
  Press(vkNext);
  Check(View.Document.Caret.Para > 10, 'a page down');
  Press(vkPrior);
  CheckText('0:0', Caret, 'and up');
  View.ScrollTo(WordPlace(100, 0));
  Check(PointOf(100, 0).Y < 80, 'a place at the top');
  Check(Widget.Host.MouseWheel([], 1200, 100, 100), 'the wheel');
  Check(PointOf(100, 0).Y > 80, 'moves the page');
end;

procedure TestClipboard;
begin
  Start;
  Enter('plain bold');
  View.Document.Select(WordPlace(0, 6), WordPlace(0, 10));
  Press(Ord('B'), [ssMeta]);
  Check(wrBold in View.Document.CaretLook.Look.IsOn, 'bold');
  View.CopyToClipboard;
  CheckText('bold', Clipboard.AsText, 'the clipboard has the text');
  Press(vkDown, [ssMeta]);
  Press(vkReturn);
  View.Document.FormatText([SwitchProp('w:b', False)]);
  View.PasteFromClipboard;
  CheckText('bold', Text(1), 'pasted');
  View.Document.Select(WordPlace(1, 1), WordPlace(1, 2));
  Check(wrBold in View.Document.CaretLook.Look.IsOn, 'with its look');
  Press(vkDown, [ssMeta]);
  Clipboard.AsText := 'a'#13#10'b';
  View.PasteFromClipboard;
  CheckText('b', Text(2), 'lines become paragraphs');
  View.Document.SelectAll;
  View.CutToClipboard;
  CheckText('', Text(0), 'cut');
  View.PasteFromClipboard;
  CheckText('plain bold', Text(0), 'and back');
end;

procedure TestTables;
var
  P: TPoint;
  Left, RowTop: Integer;
  R: TRect;
begin
  Start;
  Enter('above');
  Press(vkReturn);
  InsertWordTable(View.Document, 2, 3);
  Enter('a');
  Press(vkTab);
  Enter('b');
  Press(vkTab);
  Enter('c');
  Press(vkTab);
  Enter('d');
  Check(View.Document.Story.CellOf(View.Document.Caret.Para).Row = 1, 'Tab goes to the next row');
  Press(vkTab);
  Press(vkTab);
  Press(vkTab);
  Check(Length(View.Document.Story.CellOf(View.Document.Caret.Para).Table.Rows) = 3,
    'behind the last cell Tab makes a row');
  Press(vkTab, [ssShift]);
  Check(View.Document.Story.CellOf(View.Document.Caret.Para).Row = 1, 'Shift+Tab goes back');
  { Cells are selected with the mouse. }
  Drag(PointOf(1, 0), PointOf(5, 0));
  Check(SelectedCells(View.Document).IsWide, 'more than one cell');
  Check(Pos('#C5C9F2', Drawn) > 0, 'they are colored');
  Keep('table');
  { The line behind the first column }
  Click(PointOf(1, 0));
  R := View.CaretRect(WordPlace(2, 0));
  Left := R.Left;
  P := Point(R.Left - 7, (R.Top + R.Bottom) div 2);
  Widget.Host.MouseMove([], P.X, P.Y);
  Check(View.Cursor = crHSplit, 'the line can be pulled');
  Drag(P, Point(P.X + 40, P.Y));
  Check(Abs(View.CaretRect(WordPlace(2, 0)).Left - Left - 40) <= 2, 'the column is wider');
  { The line below the first row }
  R := View.CaretRect(WordPlace(4, 0));
  RowTop := R.Top;
  P := Point(R.Left + 20, View.CaretRect(WordPlace(1, 0)).Bottom);
  while (View.Cursor <> crVSplit) and (P.Y < R.Bottom) do
  begin
    Inc(P.Y);
    Widget.Host.MouseMove([], P.X, P.Y);
  end;
  Check(View.Cursor = crVSplit, 'the line below can be pulled');
  Drag(P, Point(P.X, P.Y + 40));
  Check(Abs(View.CaretRect(WordPlace(4, 0)).Top - RowTop - 40) <= 3, 'the row is higher');
end;

procedure TestPictures;
var
  Item: TWordItem;
  Before: Double;

  function Picture: TWordItem;
  var
    I: Integer;
  begin
    View.PageCount;
    Result := Default(TWordItem);
    for I := 0 to View.Pages[0].Items.Count - 1 do
      if View.Pages[0].Items[I].Kind = wiDrawing then
        Result := View.Pages[0].Items[I];
  end;

  { A place in the picture, from 0 to 1. The text begins at 72 points. }
  function Inside(X, Y: Double): TPoint;
  var
    Pixels: Double;
  begin
    Pixels := View.Scale * 96 / 72;
    Result.X := View.CaretRect(WordPlace(0, 0)).Left + Round((Item.X - 72 + Item.Width * X) *
      Pixels);
    Result.Y := 24 + Round((Item.Y + Item.Height * Y) * Pixels);
  end;

begin
  Start;
  View.Scale := 0.5;
  Enter('x');
  View.InsertPictureFile(Root + '/apps/docs/build/icon.png');
  View.ScrollY := 0;
  Item := Picture;
  Check(Item.Width > 0, 'the picture is there');
  Before := Item.Width;
  Click(Inside(0.5, 0.5));
  Check(View.Document.DrawingAt(View.Document.SelectionStart) <> nil, 'a click selects it');
  Check(Pos('#4338CA', UpperCase(Drawn)) > 0, 'it has handles');
  Keep('picture');
  Drag(Inside(1, 1), Inside(0.5, 0.5));
  Check(Abs(Picture.Width - Before / 2) < 4, Format('half as large: %.1f, not %.1f',
    [Picture.Width, Before / 2]));
  Press(Ord('Z'), [ssMeta]);
  Check(Abs(Picture.Width - Before) < 0.1, 'taken back');
  View.Scale := 1;
end;

procedure TestHeaders;
var
  P: TPoint;
begin
  Start;
  Enter('text');
  Press(vkReturn, [ssMeta]);
  Enter('more');
  View.EditHeader(True);
  Check(View.InHeader, 'in the header');
  Enter('top ');
  View.Document.InsertField('PAGE');
  Check(Pos('>top', Drawn) > 0, 'the header is seen');
  Check(View.CurrentPage = 1, 'on the page where it was opened');
  Keep('header');
  Press(vkEscape);
  Check(not View.InHeader, 'Escape goes back to the text');
  View.EditHeader(False);
  Enter('bottom');
  View.CloseHeader;
  { Two clicks above the text open it. }
  View.ScrollY := 0;
  P := Point(View.Width div 2, 60);
  Click(P);
  Check(not View.InHeader, 'one click does not');
  Drag(P, P);
  Check(View.InHeader, 'two do');
  CheckText('top ', Copy(Text(0), 1, 4), 'the right one');
  P := PointOf(0, 0);
  Drag(Point(P.X, 400), Point(P.X, 400));
  Drag(Point(P.X, 400), Point(P.X, 400));
  Check(not View.InHeader, 'two clicks in the text close it');
end;

procedure TestFiles;
var
  Name: string;
begin
  Start;
  Enter('saved');
  Check(View.Document.Modified, 'changed');
  Name := GetTempDir + 'arti-word-view.docx';
  View.SaveToFile(Name);
  Check(not View.Document.Modified, 'not changed after it was saved');
  View.LoadFromFile(Name);
  CheckText('saved', Text(0), 'read again');
  View.ReadOnly := True;
  Enter('x');
  Press(vkBack);
  CheckText('saved', Text(0), 'only to be read');
  View.ReadOnly := False;
  DeleteFile(Name);
end;

{ Anything can happen at any place, and it is always drawn. }
procedure TestMany(const Name: string);
const
  Keys: array[0..13] of Word = (vkLeft, vkRight, vkUp, vkDown, vkHome, vkEnd, vkPrior, vkNext,
    vkReturn, vkBack, vkDelete, vkTab, vkEscape, Ord('Z'));
var
  Step: Integer;
  Shift: TShiftState;
  P: TPoint;
begin
  Open(Name);
  RandSeed := 11;
  try
    for Step := 1 to 400 do
    begin
      Shift := [];
      if Random(3) = 0 then
        Include(Shift, ssShift);
      if Random(6) = 0 then
        Include(Shift, ssMeta);
      case Random(8) of
        0..3: Press(Keys[Random(Length(Keys))], Shift);
        4: Enter('새 word');
        5: Drag(Point(Random(View.Width), Random(View.Height)), Point(Random(View.Width),
          Random(View.Height)), Shift - [ssMeta]);
        6:
          begin
            P := Point(Random(View.Width), Random(View.Height));
            Click(P);
            Drag(P, P);
          end;
        7:
          begin
            View.CopyToClipboard;
            if Random(2) = 0 then
              View.PasteFromClipboard;
            View.ScrollY := Random(3000);
          end;
      end;
      if Step mod 5 = 0 then
        Drawn;
    end;
    Check(True, Name);
  except
    on E: Exception do
    begin
      Check(False, Format('%s, step %d: %s', [Name, Step, E.Message]));
      DumpExceptionBackTrace(Output);
    end;
  end;
end;

begin
  Application.Initialize;
  Root := ExcludeTrailingPathDelimiter(ExpandFileName(ParamStr(1)));
  OutFolder := ParamStr(2);
  Form := TForm.CreateNew(nil);
  Events := TEvents.Create;
  try
    Form.SetBounds(0, 0, 900, 700);
    View := TWordView.Create(Form);
    View.Parent := Form;
    View.SetBounds(0, 0, 900, 700);
    View.OnChange := Events.Changed;
    View.OnZoom := Events.Zoomed;
    View.OnLink := Events.Linked;
    Form.Show;
    TestPages;
    TestLooks;
    TestTyping;
    TestMouse;
    TestScrolling;
    TestClipboard;
    TestTables;
    TestPictures;
    TestHeaders;
    TestFiles;
    TestMany('apps/docs/tests/pagination-corpus/docx/kitchen-sink.docx');
    TestMany('apps/docs/tests/pagination-corpus/docx/06-with-footnotes.docx');
    TestMany('apps/docs/tests/pagination-corpus/docx/11-multi-tables.docx');
    TestMany('apps/docs/tests/pagination-corpus/docx/22-two-columns.docx');
    TestMany('packages/docx2hwp/tests/fixtures/notice.docx');
    Check(Events.Changes > 0, 'the events');
  finally
    Form.Free;
    Events.Free;
  end;
  WriteLn(Checks, ' checks, ', Failures, ' failed');
  if Failures > 0 then
    Halt(1);
end.
