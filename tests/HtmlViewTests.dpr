{ Tests of the editor for HTML documents without a screen: what the page would say is sent to it
  here, and what the page would be told is read. Also of the pictures beside a document and of
  the server for the preview. }
program HtmlViewTests;

{$mode delphi}{$H+}

uses
  {$ifdef unix}cwstring, {$endif}SysUtils, Classes, Vcl.Backend, Vcl.Backend.Headless, Vcl.Forms,
  Vcl.Controls, Vcl.Clipbrd, Vcl.CodeEditor, Vcl.VectorGraphics, Office.Json, Office.Ui,
  Office.Cef, Office.Html.Map, Office.Html.Edit, Office.Html.Page, Office.Html.Serve,
  Office.Html.Assets, Office.HtmlPreview, Office.HtmlView;

const
  Page = '<!DOCTYPE html>'#10'<html><head><title>t</title></head>'#10'<body>'#10 +
    '  <h1 id="a" class="x y">제목</h1>'#10'  <p>첫 <b>글</b></p>'#10 +
    '  <p>둘째</p>'#10'  <img src="assets/a.png" alt="그림">'#10'</body></html>'#10;
  Deck = '<!DOCTYPE html>'#10'<html><head><style>.slide{width:960px;height:540px}</style></head>' +
    #10'<body>'#10'<section class="slide"><h2>하나</h2><p>가</p></section>'#10 +
    '<section class="slide" data-notes="메모"><h2>둘</h2><p>나</p></section>'#10 +
    '<section class="slide"><h2>셋</h2><p>다</p></section>'#10'</body></html>'#10;

type
  TWatcher = class
    Problems, Commands: TStringList;
    Changes: Integer;
    procedure Got(Sender: TObject; const Text: string);
    procedure Changed(Sender: TObject);
    procedure Command(Sender: TObject; const Text: string);
  end;

var
  Count, Failed: Integer;
  Form: TForm;
  View: THtmlView;
  Watcher: TWatcher;
  Folder: string;

procedure TWatcher.Got(Sender: TObject; const Text: string);
begin
  Problems.Add(Text);
end;

procedure TWatcher.Changed(Sender: TObject);
begin
  Inc(Changes);
end;

procedure TWatcher.Command(Sender: TObject; const Text: string);
begin
  Commands.Add(Text);
end;

procedure Check(const Title, Got, Wanted: string); overload;
begin
  Inc(Count);
  if Got = Wanted then
    Exit;
  Inc(Failed);
  WriteLn('Failed: ', Title);
  WriteLn('  got    ', Got);
  WriteLn('  wanted ', Wanted);
end;

procedure Check(const Title: string; Got, Wanted: Integer); overload;
begin
  Check(Title, IntToStr(Got), IntToStr(Wanted));
end;

procedure Check(const Title: string; Value: Boolean); overload;
begin
  Check(Title, BoolToStr(Value, True), 'True');
end;

procedure WriteText(const FileName, Text: string);
var
  Stream: TFileStream;
begin
  Stream := TFileStream.Create(FileName, fmCreate);
  if Text <> '' then
    Stream.WriteBuffer(Text[1], Length(Text));
  Stream.Free;
end;

function ReadText(const FileName: string): string;
var
  Stream: TFileStream;
begin
  Result := '';
  if not FileExists(FileName) then
    Exit('(no file)');
  Stream := TFileStream.Create(FileName, fmOpenRead);
  SetLength(Result, Stream.Size);
  if Result <> '' then
    Stream.ReadBuffer(Result[1], Length(Result));
  Stream.Free;
end;

{ As the inspector in the page says it }
procedure Say(const Rest: string);
begin
  View.Preview.Receive(Format('{"version":%d,%s}', [View.Map.Version, Rest]));
end;

{ Only the numbers after the first }
function Short(const Path: string): string;
begin
  Result := StringReplace(Path, ':nth-of-type(1)', '', [rfReplaceAll]);
end;

function SidOf(const Path: string): Integer;
var
  I: Integer;
begin
  for I := 0 to View.Map.Count - 1 do
    if Short(View.Map[I].Path) = Path then
      Exit(View.Map[I].Sid);
  Result := 0;
end;

procedure Pick(Sid: Integer; const Text, Classes: string; Children: Integer;
  const Rest: string = '"textRun":null,"textRunIndex":-1,"inlineEditable":false');
begin
  Say(Format('"type":"gx:select","dynamic":false,"element":{"sid":%d,"tag":"x","className":"%s",' +
    '"childElementCount":%d,"text":"%s","computed":{"fontSize":"16","fontWeight":"400",' +
    '"fontStyle":"normal","width":"100","height":"50"},%s}', [Sid, Classes, Children, Text, Rest]));
end;

function LastSent(const Kind: string): string;
var
  I: Integer;
begin
  for I := View.Preview.Sent.Count - 1 downto 0 do
    if Pos('"' + Kind + '"', View.Preview.Sent[I]) > 0 then
      Exit(View.Preview.Sent[I]);
  Result := '';
end;

procedure Load(const Text: string);
begin
  WriteText(Folder + 'page.html', Text);
  View.LoadFromFile(Folder + 'page.html');
  View.PushNow;
  Watcher.Problems.Clear;
end;

procedure TestSelection;
var
  Heading, Second: Integer;
begin
  Load(Page);
  Check('Not modified', not View.Modified);
  Heading := SidOf('html > body > h1');
  Check('Heading', Heading > 0);
  Say('"type":"gx:ready","title":"t","docHeight":100');
  Check('Mode', LastSent('gx:setMode'), '{"type":"gx:setMode","mode":"inspect"}');
  Pick(Heading, '제목', 'y x', 0, '"textRun":"제목","textRunIndex":0,"inlineEditable":true');
  Check('Selected', View.Selected, Heading);
  Check('Is as the source', Ord(View.State), Ord(esPlain));
  Check('Size', View.StyleOf('fontSize'), '16');
  Check('Text', View.TextRun, '제목');
  Check('Can be edited', View.CanEditText);
  Pick(Heading, '제목 2', 'y x', 0);
  Check('Changed by a script', Ord(View.State), Ord(esChanged));
  Say('"type":"gx:select","dynamic":true,"element":{"sid":null}');
  Check('Made by a script', Ord(View.State), Ord(esMade));
  Check('Nothing selected', View.Selected, 0);
  Check('It is said', Watcher.Problems.Count, 1);
  { Of a page that is gone }
  View.Preview.Receive(Format('{"version":99999,"type":"gx:select","element":{"sid":%d}}', [Heading]));
  Check('Old page', View.Selected, 0);
  View.Preview.Receive('nonsense');
  View.Preview.Receive('[1]');

  Second := SidOf('html > body > p:nth-of-type(2)');
  Pick(Heading, '제목', 'x y', 0);
  Say(Format('"type":"gx:multiSelect","sids":[%d,%d,99999,-1,2.5]', [Second, Second]));
  Check('Two', Length(View.SelectedSids), 2);
  Say('"type":"gx:keyCommand","command":"next"');
  Check('Next', Short(View.Element.Path), 'html > body > p');
  Check('The page is told', LastSent('gx:select'),
    Format('{"type":"gx:select","sid":%d}', [View.Selected]));
  Say('"type":"gx:keyCommand","command":"child"');
  Check('Child', View.Element.Tag, 'b');
  Say('"type":"gx:keyCommand","command":"parent"');
  Say('"type":"gx:keyCommand","command":"parent"');
  Check('Not the body', View.Element.Tag, 'p');
  Say('"type":"gx:keyCommand","command":"escape"');
  Check('None', View.Selected, 0);
  Say('"type":"gx:keyCommand","command":"present"');
  Check('For the window', Watcher.Commands.CommaText, 'present');
end;

procedure TestChanges;
var
  Heading, Version: Integer;
  Settings: THtmlSettings;
begin
  Load(Page);
  Heading := SidOf('html > body > h1');
  Pick(Heading, '제목', 'x y', 0, '"textRun":"제목","textRunIndex":0,"inlineEditable":true');
  View.SetStyleValue('color', '#ff0000');
  Check('Shown at once', LastSent('gx:previewStyle'),
    Format('{"type":"gx:previewStyle","sid":%d,"styles":{"color":"#ff0000"}}', [Heading]));
  Check('Not in the source yet', View.Text, Page);
  Check('But modified', View.Modified);
  Check('New value', View.StyleOf('color'), '#ff0000');
  View.SetStyleValue('font-size', '20px');
  Check('Without px', View.StyleOf('fontSize'), '20');
  Version := View.Map.Version;
  View.Flush;
  Check('In the source', Pos('<h1 id="a" class="x y" style="color: #ff0000; font-size: 20px">',
    View.Text) > 0);
  Check('One change', View.Map.Version, Version + 1);
  Check('Still selected', View.Selected, Heading);
  { The page that is shown stays and may speak for the old version. }
  View.Preview.Receive(Format('{"version":%d,"type":"gx:resize","sid":%d,"styles":{"width":"40px",' +
    '"height":null}}', [Version, Heading]));
  View.Flush;
  Check('Resized', Pos('width: 40px', View.Text) > 0);
  View.Undo;
  View.Undo;
  Check('Undone', View.Text, Page);
  Check('As it was saved', not View.Modified);
  View.Redo;
  Check('Redone', Pos('#ff0000', View.Text) > 0);
  View.Undo;

  View.PushNow;
  Say(Format('"type":"gx:textEditCommit","sid":%d,"textNodeIndex":0,"newText":"새 <제목>"',
    [Heading]));
  Check('Typed', Pos('>새 &lt;제목></h1>', View.Text) + Pos('>새 &lt;제목&gt;</h1>', View.Text) > 0);
  View.Undo;
  Check('Typing undone', View.Text, Page);

  View.PushNow;
  Pick(Heading, '제목', 'x y', 0, '"textRun":"제목","textRunIndex":0,"inlineEditable":true');
  Say(Format('"type":"gx:textSelect","sid":%d,"textNodeIndex":0,"start":1,"end":2,"text":"목"',
    [Heading]));
  Say('"type":"gx:keyCommand","command":"bold"');
  Check('Bold part', Pos('제<strong>목</strong>', View.Text) > 0);
  View.Undo;

  Pick(Heading, '제목', 'x y', 0);
  View.WrapText('strong');
  View.Flush;
  Check('All bold', Pos('font-weight: 700', View.Text) > 0);
  View.Undo;
  View.PushNow;
  Pick(Heading, '제목', 'x y', 0);
  Check('Cannot go up', not View.CanMove(False));
  View.MoveSelected(True);
  Check('Moved', Pos('</p>'#10'  <h1', View.Text) > 0);
  Check('Follows', View.Element.Tag, 'h1');
  View.DuplicateSelected;
  Check('Twice', Length(View.Text) > Length(Page) + 20);
  Check('The first one', View.Element.Tag, 'h1');
  View.RemoveSelected;
  Check('Nothing after removing', View.Selected, 0);
  while View.CanUndo do
    View.Undo;
  Check('All undone', View.Text, Page);

  { Two at once. Moving has given the elements other numbers. }
  View.PushNow;
  Heading := SidOf('html > body > h1');
  Pick(Heading, '제목', 'x y', 0);
  Say(Format('"type":"gx:multiSelect","sids":[%d]', [SidOf('html > body > p:nth-of-type(2)')]));
  Settings := nil;
  AddSetting(Settings, 'color', '#00ff00');
  View.SetStyles(Settings);
  View.DuplicateSelected;
  Check('Copies of both', Length(View.SelectedSids), 2);
  Check('The other one', View.Map.Find(View.Extras[0]).Tag, 'p');
  Check('Copies have the color', Length(View.Text) -
    Length(StringReplace(View.Text, '#00ff00', '', [rfReplaceAll])), 28);
  while View.CanUndo do
    View.Undo;

  View.Select(0);
  View.InsertNew(niParagraph);
  Check('Inserted', View.Element.Tag, 'p');
  Say('"type":"gx:ready","title":"t","docHeight":100');
  Check('Not before the new page', LastSent('gx:beginTextEdit'), '');
  View.PushNow;
  View.Undo;
  View.InsertNew(niHeading);
  View.PushNow;
  Say('"type":"gx:ready","title":"t","docHeight":100');
  Check('Typing begins', LastSent('gx:beginTextEdit'),
    Format('{"type":"gx:beginTextEdit","sid":%d}', [View.Selected]));
  while View.CanUndo do
    View.Undo;
  Check('Problems', Watcher.Problems.Text, '');
end;

procedure TestSource;
begin
  Load(Page);
  View.Mode := vmSplit;
  Check('Both', View.Source.Visible and View.Preview.Visible);
  View.Source.SetFocus;
  View.Source.SetCaret(4, 6);
  Check('Element at the caret', Short(View.Element.Path), 'html > body > p');
  View.Source.SetCaret(4, 7);
  (View.Source.Widget as THeadlessWidget).Host.TextInput('가');
  Check('Typed', Pos('<p>첫 가<b>', View.Text) + Pos('<p>첫가 <b>', View.Text) > 0);
  Check('What begins at the caret', Short(View.Element.Path), 'html > body > p > b');
  View.Undo;
  Check('Typing undone', View.Text, Page);
  Check('Found', View.Find('둘째', False, False));
  Check('Element of the match', Short(View.Element.Path), 'html > body > p:nth-of-type(2)');
  Check('Not found', not View.Find('없는 말', False, False));
  Check('Replaced', View.ReplaceAll('<p>', '<p class="q">', True), 2);
  Check('One step', Pos('class="q"', View.Text) > 0);
  View.Undo;
  Check('Replacing undone', View.Text, Page);
  View.Mode := vmSource;
  Check('Only the source', View.Source.Visible and (View.Source.Width >= View.Width - 2));
  View.Mode := vmPreview;
  Check('Only the page', not View.Source.Visible);
end;

procedure TestSlides;
var
  First, Third: Integer;

  procedure Report(Current: Integer; const Canvas: string);
  var
    Sids: string;
    I: Integer;
  begin
    Sids := '';
    for I := 0 to View.Map.Count - 1 do
      if View.Map[I].Tag = 'section' then
        Sids := Sids + ',' + IntToStr(View.Map[I].Sid);
    Delete(Sids, 1, 1);
    Say(Format('"type":"gx:slides","count":%d,"current":%d,"width":960,"height":540,"sids":[%s],' +
      '"canvas":%s', [Length(Sids) - Length(StringReplace(Sids, ',', '', [rfReplaceAll])) + 1,
      Current, Sids, Canvas]));
  end;

begin
  Load(Deck);
  Report(0, '{"width":960,"height":540}');
  Check('Three slides', View.SlideCount, 3);
  Check('List', View.Rail.Visible and (View.Rail.FindPart('둘') <> nil));
  Check('Notes', View.Notes.Visible);
  Check('No note', View.Notes.Memo.Text, '');
  First := SidOf('html > body > section > h2');
  Pick(First, '하나', '', 0);
  View.Rail.ClickPart(View.Rail.FindPart('둘'));
  Check('Second', View.Slide, 1);
  Check('Told', LastSent('gx:goToSlide'), '{"type":"gx:goToSlide","index":1}');
  Check('Nothing selected on another slide', View.Selected, 0);
  { It still tells of the first one. }
  Report(0, '{"width":960,"height":540}');
  Check('On its way', View.Slide, 1);
  Say('"type":"gx:landed","index":1');
  Report(1, '{"width":960,"height":540}');
  Check('Note', View.Notes.Memo.Text, '메모');
  View.Notes.Memo.Text := '새 "메모"';
  View.Notes.Memo.Modified := True;
  Check('Note is a change', View.Modified);
  View.CommitNote;
  Check('Note written', Pos('data-notes="새 &quot;메모&quot;"', View.Text) > 0);
  View.Undo;
  Check('Note undone', View.Text, Deck);
  View.PushNow;
  Say('"type":"gx:landed","index":1');
  Report(1, '"viewport"');
  { The page took the text itself and goes on with its first number. }
  First := View.Map.Version;
  Say(Format('"type":"gx:textEditCommit","sid":%d,"textNodeIndex":0,"newText":"두 번째"',
    [SidOf('html > body > section:nth-of-type(2) > h2')]));
  Check('Typed', Pos('두 번째', View.Text) > 0);
  View.Preview.Receive(Format('{"version":%d,"type":"gx:slides","count":3,"current":1,' +
    '"width":960,"height":540,"sids":[%d,%d,%d],"canvas":null}', [First,
    SidOf('html > body > section'), SidOf('html > body > section:nth-of-type(2)'),
    SidOf('html > body > section:nth-of-type(3)')]));
  Check('Slides can still change', View.CanEditSlide(1));
  View.Undo;
  View.PushNow;
  Say('"type":"gx:landed","index":1');
  Report(1, '"viewport"');
  View.AddSlide(1);
  Check('Added', Pos('슬라이드 제목', View.Text) > Pos('둘', View.Text));
  Check('Shows the new one', View.Slide, 2);
  Check('Waits for the page', View.CanEditSlide(2) = False);
  Say('"type":"gx:landed","index":2');
  Report(2, 'null');
  Check('Four', View.SlideCount, 4);
  View.MoveSlide(2, 0);
  Check('First now', Pos('슬라이드 제목', View.Text) < Pos('하나', View.Text));
  Check('Shown', View.Slide, 0);
  Report(0, 'null');
  View.DuplicateSlide(0);
  Say('"type":"gx:landed","index":1');
  Report(1, 'null');
  Check('Five', View.SlideCount, 5);
  View.RemoveSlide(1);
  Say('"type":"gx:landed","index":1');
  Report(1, 'null');
  View.RemoveSlide(0);
  Report(0, 'null');
  Check('The old ones', View.Text, Deck);
  { Undoing shows the slide where something changes. }
  Third := SidOf('html > body > section:nth-of-type(3) > p');
  View.ShowSlide(2);
  Say('"type":"gx:landed","index":2');
  Pick(Third, '다', '', 0);
  View.RemoveSelected;
  View.PushNow;
  Say('"type":"gx:landed","index":2');
  Report(2, 'null');
  View.ShowSlide(0);
  Say('"type":"gx:landed","index":0');
  View.Undo;
  Check('Goes to the change', View.Slide, 2);
  { A page that lies }
  Say('"type":"gx:slides","count":100000,"current":0,"width":1,"height":1,"sids":[]');
  Say('"type":"gx:slides","count":2,"current":-1,"width":1,"height":1,"sids":[]');
  Check('Not believed', View.SlideCount, 3);
end;

procedure TestStage;
begin
  Load(Page);
  View.Device := hdPaper;
  Check('Paper', Pos('"paper":{"width":', LastSent('gx:setPaged')) > 0);
  Say('"type":"gx:paged","pages":3,"sheet":"#fffef0"');
  Check('Pages', View.PageCount, 3);
  Check('List of pages', View.Rail.Visible and (View.Rail.FindPart('3쪽') <> nil));
  Say('"type":"gx:paged","pages":9,"sheet":"red;}body{"');
  Check('No tricks', View.PageCount, 3);
  View.Rail.ClickPart(View.Rail.FindPart('3쪽'));
  Check('Scrolls', Pos('"y":', LastSent('gx:scrollTo')) > 0);
  Say('"type":"gx:scroll","y":2300');
  Check('Page that is read', View.PaperPage, 2);
  View.Device := hdDesktop;
  Check('Back', LastSent('gx:setPaged'), '{"type":"gx:setPaged","paper":null}');
  Check('No list', not View.Rail.Visible);
  Say('"type":"gx:zoom","delta":-120,"deltaMode":0');
  Check('Larger', View.Zoom, 110);
  Say('"type":"gx:keyCommand","command":"zoomReset"');
  View.Zoom := 1000;
  Check('Not too large', View.Zoom, 200);
  View.Zoom := 100;
end;

procedure TestClipboard;
var
  Heading: Integer;
begin
  Load(Page);
  Heading := SidOf('html > body > h1');
  Pick(Heading, '제목', 'x y', 0);
  View.CopySelected;
  Check('Plain text', Trim(Clipboard.AsText), '제목');
  View.Paste;
  Check('Pasted', Pos('제목</h1>', Copy(View.Text, Pos('</h1>', View.Text) + 5, MaxInt)) > 0);
  Check('Another id', Pos('id="a"', Copy(View.Text, Pos('id="a"', View.Text) + 3, MaxInt)), 0);
  View.Undo;
  Clipboard.AsText := '하나 <b>'#13#10'둘';
  View.Paste;
  Check('Lines', Pos('<p>하나 &lt;b&gt;</p>', View.Text) > 0);
  View.Undo;
  View.CutSelected;
  while View.CanUndo do
    View.Undo;
  Check('As before', View.Text, Page);
end;

procedure TestFiles;
const
  Mixed = #$EF#$BB#$BF'<p>a</p>'#13#10'<p>b</p>'#10'<p>c</p>'#13'<p>d</p>';
var
  Png, Text, Copied: string;
  Data: TBytes;
  Skipped: TStringList;
begin
  { Nothing changed: the same bytes }
  Load(Mixed);
  View.SaveToFile(Folder + 'page.html');
  Check('Same bytes', ReadText(Folder + 'page.html'), Mixed);
  View.Select(SidOf('html > body > p'));
  Load('<p>a</p>'#13#10'<p>b</p>'#13#10);
  View.ReplaceRange(3, 4, '가');
  View.SaveToFile(Folder + 'page.html');
  Check('Ends of lines', ReadText(Folder + 'page.html'), '<p>가</p>'#13#10'<p>b</p>'#13#10);
  Check('Saved', not View.Modified);

  { Pictures }
  Png := #$89'PNG'#13#10#$1A#10'0123456789';
  Data := BytesOf(Png);
  Check('Picture', AddPicture(Folder + 'page.html', 'a b?.PNG', Data), 'assets/a_b_.png');
  Check('Another name', AddPicture(Folder + 'page.html', 'a b?.PNG', Data), 'assets/a_b_-1.png');
  Check('No folders', AddPicture(Folder + 'page.html', '../../x/.png', Data), 'assets/png');
  Text := ReadText(Folder + 'assets/' + AssetListName);
  Check('List', Copy(Text, 1, 52), '{'#10'  "version": 1,'#10'  "files": ['#10'    {'#10 +
    '      "name": "');
  Check('Digest', Pos('"sha256": "', Text) > 0);
  Check('Waits', Pos('"pending": {'#10'    "page.html": ['#10'      "a_b_-1.png",', Text) > 0);
  Load('<img src=''assets/a_b_.png?''><img src=assets/a_b_.png><p style="background:url(&quot;' +
    'assets/a_b_-1.png&quot;)"></p><img src="http://x/y.png"><img src="../secret.png">'#10);
  View.ReplaceRange(0, 0, '<p>x</p>');
  View.SaveToFile(Folder + 'page.html');
  Text := ReadText(Folder + 'assets/' + AssetListName);
  Check('Used', Pos('"documents": {'#10'    "page.html": ['#10'      "a_b_-1.png",'#10 +
    '      "a_b_.png"'#10'    ]', Text) > 0);
  Check('No longer waiting', Pos('"pending": {}', Text) > 0);

  Check('Inside', PictureFile(Folder + 'page.html', 'assets/a_b_%2Epng') <> '');
  Check('Outside', PictureFile(Folder + 'page.html', '../page.html'), '');
  Check('Address', PictureFile(Folder + 'page.html', 'file:///etc/passwd'), '');
  Skipped := TStringList.Create;
  Text := SingleFileHtml(View.Text, Folder + 'page.html', Skipped);
  Check('In the page', Pos('<img src="data:image/png;base64,iVBORw0KGgowMTIzNDU2Nzg5">', Text) > 0);
  Check('In the style', Pos('url(&quot;data:image/png;base64,', Text) > 0);
  Check('Left out', Skipped.CommaText, 'assets/a_b_.png?,../secret.png');
  Skipped.Free;
  Check('Name', SingleFileName('a.single'), 'a.single');

  { To another folder }
  ForceDirectories(Folder + 'other/assets');
  WriteText(Folder + 'other/assets/a_b_.png', 'taken');
  View.SaveToFile(Folder + 'other/new.html');
  Copied := ReadText(Folder + 'other/new.html');
  Check('New name', Pos('<img src="assets/a_b_-1.png">', Copied) > 0);
  Check('Not over the other one', ReadText(Folder + 'other/assets/a_b_.png'), 'taken');
  Check('Copied', ReadText(Folder + 'other/assets/a_b_-1.png'), Png);
  Check('Name of the view', View.FileName, Folder + 'other/new.html');

  View.NewPage;
  View.Mode := vmPreview;
  Check('New page', View.IsEmpty and View.Start.Visible and not View.Preview.Visible);
  View.Start.ClickPart(View.Start.FindPart('회의록 (1페이지)'));
  Check('Template', not View.IsEmpty and not View.Start.Visible and View.Preview.Visible);
  View.Undo;
  Check('Offers them again', View.Start.Visible);
  View.Start.ClickPart(View.Start.FindPart('빈 페이지'));
  Check('Empty one', not View.Start.Visible);
end;

procedure TestServer;
var
  Id: Integer;
  Answer: TCefAnswer;

  function Ask(const Url: string; const Accept: string = '*/*'): Integer;
  begin
    Answer := ServePreview(Url, Accept);
    Result := Answer.Status;
  end;

begin
  Id := NewView;
  ShowText(Id, 'page', '<p>한글</p>');
  Check('Page', Ask(ViewUrl(Id, 'page') + '?v=3'), 200);
  Check('Its text', StringOf(Answer.Data), '<p>한글</p>');
  Check('Its type', Copy(Answer.MimeType, 1, 9), 'text/html');
  Check('No such page', Ask(ViewUrl(Id, 'other')), 404);
  Check('No folder yet', Ask(AssetBaseHref(Folder) + 'assets/a_b_.png') <> 200);
  ShowFolderOf(Id, Folder + 'page.html');
  Check('Picture', Ask(AssetBaseHref(Folder) + 'assets/a_b_.png'), 200);
  Check('Type of a picture', Answer.MimeType, 'image/png');
  Check('Out of the folder', Ask(AssetBaseHref(Folder) + '../../../../../../etc/passwd') <> 200);
  Check('Hidden dots', Ask(AssetBaseHref(Folder) + '%2E%2E/%2E%2E/%2E%2E/etc/passwd') <> 200);
  Check('Elsewhere', Ask('html-asset://local/etc/passwd') <> 200);
  ForgetView(Id);
  Check('Closed again', Ask(AssetBaseHref(Folder) + 'assets/a_b_.png') <> 200);
end;

begin
  SetMultiByteConversionCodePage(CP_UTF8);
  Application.Initialize;
  Folder := IncludeTrailingPathDelimiter(GetTempDir) + Format('html-view-%d/', [GetProcessID]);
  ForceDirectories(Folder);
  Watcher := TWatcher.Create;
  Watcher.Problems := TStringList.Create;
  Watcher.Commands := TStringList.Create;
  Form := TForm.CreateNew(nil);
  Form.SetBounds(0, 0, 1100, 800);
  View := THtmlView.Create(Form);
  View.Parent := Form;
  View.Align := alClient;
  View.OnProblem := Watcher.Got;
  View.OnChange := Watcher.Changed;
  View.OnCommand := Watcher.Command;
  Form.Show;
  TestSelection;
  TestChanges;
  TestSource;
  TestSlides;
  TestStage;
  TestClipboard;
  TestFiles;
  TestServer;
  Form.Free;
  WriteLn('HtmlViewTests: ', Count, ' checks, ', Failed, ' failed');
  if Failed > 0 then
    Halt(1);
end.
